using System.Collections.Generic;
using System.Globalization;

namespace PptSelectionExport
{
    /// <summary>
    /// All user-visible text, in Chinese and English. The add-in follows the display
    /// language of Office: Chinese for Chinese editions, English for everything else.
    /// </summary>
    internal static class Strings
    {
        public static bool Chinese = CultureInfo.CurrentUICulture.Name.StartsWith("zh", System.StringComparison.OrdinalIgnoreCase);

        /// <summary>Office UI language ids (LCIDs) that should get the Chinese interface.</summary>
        public static bool IsChineseLcid(int lcid)
        {
            return (lcid & 0x3FF) == 0x04;   // primary language id: Chinese (zh-CN, zh-TW, zh-HK, zh-SG, zh-MO)
        }

        public static string T(string key)
        {
            string[] pair;
            if (!Table.TryGetValue(key, out pair)) return key;
            return Chinese ? pair[0] : pair[1];
        }

        public static string T(string key, params object[] args)
        {
            return string.Format(CultureInfo.InvariantCulture, T(key), args);
        }

        public static IEnumerable<string> Keys { get { return Table.Keys; } }

        // the part every align tooltip shares: what the objects are aligned to
        private const string AlignRefZh = "只选一个对象时对齐到幻灯片；打开“对齐到对象”后，以第一个选中的对象为准，它本身不动。";
        private const string AlignRefEn = " One object on its own is aligned to the slide. With Align to Object on, the first object you selected stays put and the others align to it.";

        // the part the three turning tooltips share
        private const string SpinRefZh = "\n\n和 PowerPoint 自带的三维旋转不同：对象已经转过之后，它仍然绕自己的轴转，而不是绕屏幕的轴；而且是绕物体自己的中心（厚度中点）转，立方体这类有厚度的物体在原地转，不会绕着正面甩出去。想让选框也不动，先点一次“高度”里的“中心放到地面”。每次转的角度在“步长”里选。组合作为一个整体绕自己的中心转，里面各层的厚度和高度跟着一起转（组合里的对象各自转成不同角度时，就各自绕自己的轴转）；选了多个对象时，每个对象各自绕自己的轴转，中心高度取它们整体的厚度中点，所以一摞叠好的层会一起转。每次单击都可以用 Ctrl+Z 撤销。";
        private const string SpinRefEn = "\n\nUnlike PowerPoint's own 3-D rotation, an object that is already turned still turns about its own axis, not about the screen's, and it turns about its own middle (halfway through its thickness): a thick object such as a cube turns in place instead of swinging round its face. To keep its selection box still as well, use Centre on Ground in Height once. Choose how far in Step. A group turns as one piece about its own middle, its layers keeping their thickness and heights (when the shapes in it are turned each their own way, each turns about its own axes). Several objects selected each turn about their own axes, at the height of the middle of them all, so a stack of layers turns as one. Ctrl+Z undoes each click.";

        // the part every boolean tooltip shares
        private const string MergeRefZh = "结果沿用第一个选中的形状的格式（填充、线条）：先单击它，再按住 Shift 或 Ctrl 单击其他形状。至少选 2 个形状。";
        private const string MergeRefEn = " The result keeps the format of the first shape you select: click it first, then Shift- or Ctrl-click the others. Select at least 2 shapes.";

        private static readonly Dictionary<string, string[]> Table = new Dictionary<string, string[]>
        {
            // ---- ribbon
            { "tab", new[] { "Litchi", "Litchi" } },
            { "grp.export", new[] { "导出选中内容", "Export selection" } },
            { "pdf.label", new[] { "导出 PDF", "Export PDF" } },
            { "pdf.tip", new[] { "把选中内容导出为 PDF", "Export the selection as PDF" } },
            { "pdf.super", new[] {
                "把当前选中的对象导出为矢量 PDF。页面大小就是刚好包住所有选中对象的最小矩形（含线条粗细、箭头和阴影）。未选中的对象不会出现。",
                "Saves the selected objects as a vector PDF. The page is the smallest rectangle that contains everything drawn for them (outlines, arrowheads and shadows included). Objects that are not selected are left out." } },
            { "svg.label", new[] { "导出 SVG", "Export SVG" } },
            { "svg.tip", new[] { "把选中内容导出为 SVG", "Export the selection as SVG" } },
            { "svg.super", new[] {
                "把当前选中的对象导出为 SVG 矢量图。画布大小就是刚好包住所有选中对象的最小矩形（含线条粗细、箭头和阴影）。",
                "Saves the selected objects as an SVG vector image. The canvas is the smallest rectangle that contains everything drawn for them (outlines, arrowheads and shadows included)." } },
            { "img.label", new[] { "导出图片", "Export Image" } },
            { "img.tip", new[] { "把选中内容导出为 PNG / JPG 图片", "Export the selection as a PNG / JPG picture" } },
            { "img.super", new[] {
                "把当前选中的对象导出为 PNG 或 JPG 图片（在保存对话框里选格式），清晰度由“图片分辨率”决定。PNG 支持透明背景；JPG 不支持透明，选了透明背景时会用白色。",
                "Saves the selected objects as a PNG or JPG picture (pick the format in the save dialog) at the chosen image resolution. PNG can be transparent; JPG cannot, so a transparent background becomes white." } },
            { "grp.background", new[] { "背景", "Background" } },
            { "transparent.label", new[] { "透明背景", "Transparent" } },
            { "transparent.super", new[] { "导出的文件不带任何底色。", "The exported file has no background at all." } },
            { "color.label", new[] { "纯色", "Color" } },
            { "color.tip", new[] { "纯色背景", "Solid background" } },
            { "color.super", new[] {
                "用纯色铺满整个矩形作为底色。当前颜色：#{0}。点下面的箭头可以换颜色。",
                "Fills the whole rectangle with one colour. Current colour: #{0}. Use the arrow below to change it." } },
            { "color.white", new[] { "白色", "White" } },
            { "color.lightgray", new[] { "浅灰", "Light gray" } },
            { "color.black", new[] { "黑色", "Black" } },
            { "color.cream", new[] { "米黄", "Cream" } },
            { "color.paleblue", new[] { "浅蓝", "Pale blue" } },
            { "color.more", new[] { "其他颜色…", "More colors…" } },
            { "grp.options", new[] { "选项", "Options" } },
            { "dpi.label", new[] { "分辨率", "Resolution" } },
            { "dpi.tip", new[] { "图片分辨率", "Image resolution" } },
            { "dpi.super", new[] {
                "导出 PNG / JPG 时每英寸的像素数。数值越大越清晰、文件也越大：96 适合屏幕，300 适合论文和打印，600 适合精细线条图。对 PDF 和 SVG 没有影响（它们是矢量图）。",
                "Pixels per inch for PNG / JPG export. Higher is sharper and bigger: 96 for screens, 300 for papers and print, 600 for fine line art. It does not affect PDF or SVG, which are vector formats." } },
            { "openfolder.label", new[] { "打开文件夹", "Show file" } },
            { "openfolder.tip", new[] { "完成后打开文件夹", "Show file when done" } },
            { "openfolder.super", new[] { "导出成功后在资源管理器中定位到导出的文件。", "Opens File Explorer with the exported file selected." } },

            // ---- ribbon: align
            { "grp.align", new[] { "对齐", "Align" } },
            { "align.left.label", new[] { "左对齐", "Align Left" } },
            { "align.left.super", new[] { "让选中的对象左边缘对齐，对齐到最左边的对象。" + AlignRefZh, "Lines up the left edges of the selected objects with the leftmost one." + AlignRefEn } },
            { "align.center.label", new[] { "左右居中", "Align Center" } },
            { "align.center.super", new[] { "让选中的对象在左右方向上居中，对齐到它们整体范围的竖直中线。" + AlignRefZh, "Lines up the selected objects on the vertical centre line of the whole selection." + AlignRefEn } },
            { "align.right.label", new[] { "右对齐", "Align Right" } },
            { "align.right.super", new[] { "让选中的对象右边缘对齐，对齐到最右边的对象。" + AlignRefZh, "Lines up the right edges of the selected objects with the rightmost one." + AlignRefEn } },
            { "align.top.label", new[] { "上对齐", "Align Top" } },
            { "align.top.super", new[] { "让选中的对象上边缘对齐，对齐到最上面的对象。" + AlignRefZh, "Lines up the top edges of the selected objects with the highest one." + AlignRefEn } },
            { "align.middle.label", new[] { "上下居中", "Align Middle" } },
            { "align.middle.super", new[] { "让选中的对象在上下方向上居中，对齐到它们整体范围的水平中线。" + AlignRefZh, "Lines up the selected objects on the horizontal centre line of the whole selection." + AlignRefEn } },
            { "align.bottom.label", new[] { "下对齐", "Align Bottom" } },
            { "align.bottom.super", new[] { "让选中的对象下边缘对齐，对齐到最下面的对象。" + AlignRefZh, "Lines up the bottom edges of the selected objects with the lowest one." + AlignRefEn } },
            { "distribute.h.label", new[] { "横向分布", "Distribute Horizontally" } },
            { "distribute.h.super", new[] {
                "让选中的对象左右间距相等：最左和最右的对象不动，中间的对象等距排开（至少选 3 个）。只选一个对象时在幻灯片上左右居中；打开“对齐到对象”后，其他对象在第一个选中的对象的宽度范围内等距排开。",
                "Spaces the selected objects evenly from left to right: the outermost two stay put and the ones between them move (select at least 3). One object on its own is centred on the slide. With Align to Object on, the other objects are spread evenly across the width of the first object you selected." } },
            { "distribute.v.label", new[] { "纵向分布", "Distribute Vertically" } },
            { "distribute.v.super", new[] {
                "让选中的对象上下间距相等：最上和最下的对象不动，中间的对象等距排开（至少选 3 个）。只选一个对象时在幻灯片上上下居中；打开“对齐到对象”后，其他对象在第一个选中的对象的高度范围内等距排开。",
                "Spaces the selected objects evenly from top to bottom: the outermost two stay put and the ones between them move (select at least 3). One object on its own is centred on the slide. With Align to Object on, the other objects are spread evenly across the height of the first object you selected." } },
            // ---- ribbon: rotate / flip
            { "grp.rotate", new[] { "旋转", "Rotate" } },
            { "rotate.left.label", new[] { "向左旋转 90°", "Rotate Left 90°" } },
            { "rotate.left.super", new[] { "把选中的每个对象逆时针旋转 90°，各自绕自己的中心转，位置不变。", "Turns each selected object 90° counter-clockwise about its own centre." } },
            { "rotate.right.label", new[] { "向右旋转 90°", "Rotate Right 90°" } },
            { "rotate.right.super", new[] { "把选中的每个对象顺时针旋转 90°，各自绕自己的中心转，位置不变。", "Turns each selected object 90° clockwise about its own centre." } },
            { "flip.h.label", new[] { "水平翻转", "Flip Horizontal" } },
            { "flip.h.super", new[] { "把选中的每个对象左右镜像翻转，位置不变。", "Mirrors each selected object left to right, in place." } },
            { "flip.v.label", new[] { "垂直翻转", "Flip Vertical" } },
            { "flip.v.super", new[] { "把选中的每个对象上下镜像翻转，位置不变。", "Mirrors each selected object top to bottom, in place." } },

            // ---- ribbon: stacking order
            { "grp.order", new[] { "层次", "Order" } },
            { "order.front.label", new[] { "置于顶层", "Bring to Front" } },
            { "order.front.super", new[] { "把选中的对象放到所有对象的最上面。选中多个对象时，它们之间的上下顺序不变。", "Puts the selected objects on top of everything else. Several selected objects keep their order among themselves." } },
            { "order.forward.label", new[] { "上移一层", "Bring Forward" } },
            { "order.forward.super", new[] { "把选中的对象往上移一层。", "Moves the selected objects one step towards the front." } },
            { "order.back.label", new[] { "置于底层", "Send to Back" } },
            { "order.back.super", new[] { "把选中的对象放到所有对象的最下面。选中多个对象时，它们之间的上下顺序不变。", "Puts the selected objects behind everything else. Several selected objects keep their order among themselves." } },
            { "order.backward.label", new[] { "下移一层", "Send Backward" } },
            { "order.backward.super", new[] { "把选中的对象往下移一层。", "Moves the selected objects one step towards the back." } },

            // ---- ribbon: boolean (merge shapes)
            { "grp.merge", new[] { "布尔", "Merge" } },
            { "merge.union.label", new[] { "联合", "Union" } },
            { "merge.union.super", new[] { "把选中的形状合并成一个形状，包含它们覆盖的全部区域。" + MergeRefZh, "Merges the selected shapes into one shape that covers all of them." + MergeRefEn } },
            { "merge.combine.label", new[] { "组合", "Combine" } },
            { "merge.combine.super", new[] { "把选中的形状合并成一个形状，重叠的部分镂空。" + MergeRefZh, "Merges the selected shapes into one shape with the overlapping parts cut out." + MergeRefEn } },
            { "merge.subtract.label", new[] { "剪除", "Subtract" } },
            { "merge.subtract.super", new[] { "从第一个选中的形状中剪掉其他形状盖住的部分。" + MergeRefZh, "Cuts the other shapes out of the first shape you selected." + MergeRefEn } },
            { "merge.fragment.label", new[] { "拆分", "Fragment" } },
            { "merge.fragment.super", new[] { "沿所有形状的轮廓，把它们切成多个独立的形状。" + MergeRefZh, "Cuts the shapes apart along all their outlines into separate pieces." + MergeRefEn } },

            // ---- ribbon: shape style
            { "grp.style", new[] { "样式", "Style" } },
            { "style.fill.label", new[] { "填充", "Fill" } },
            { "style.fill.tip", new[] { "形状填充颜色", "Shape fill color" } },
            { "style.fill.super", new[] {
                "给选中的形状换填充颜色：点色块立即生效。下面是“无填充”“其他颜色…”（打开选色窗口，可以输入色值）和“取色器”（从屏幕上任意位置取一个颜色）。线条没有填充，会被跳过；组合里的每个形状都会改。",
                "Changes the fill color of the selected shapes: click a swatch to apply it. Below are No Fill, More Colors… (opens the color picker, where you can type a value) and Eyedropper (takes a color from anywhere on the screen). Lines have no fill and are skipped; every shape inside a group is changed." } },
            { "style.fill.none", new[] { "无填充", "No Fill" } },
            { "style.outline.label", new[] { "轮廓", "Outline" } },
            { "style.outline.tip", new[] { "轮廓 / 线条颜色", "Outline / line color" } },
            { "style.outline.super", new[] {
                "给选中的形状换轮廓颜色，对线条和连接线就是线条本身的颜色：点色块立即生效。下面是“无轮廓”“其他颜色…”和“取色器”。",
                "Changes the outline color of the selected shapes; for lines and connectors that is the color of the line itself. Click a swatch to apply it. Below are No Outline, More Colors… and Eyedropper." } },
            { "style.outline.none", new[] { "无轮廓", "No Outline" } },
            { "style.text.label", new[] { "颜色", "Color" } },
            { "style.text.tip", new[] { "文字颜色", "Text color" } },
            { "style.text.super", new[] {
                "给文字换颜色：正在编辑文字时改选中的那几个字；选中文本框、形状或表格时改里面的全部文字（组合里的也会改）。下面是“其他颜色…”和“取色器”。图表和 SmartArt 里的文字会打开 PowerPoint 的“字体”窗口。",
                "Changes the color of text: while you edit text, of the characters selected; with text boxes, shapes or tables selected, of all their text (inside groups too). Below are More Colors… and Eyedropper. For text in charts and SmartArt PowerPoint's Font window opens." } },
            { "style.eyedropper", new[] { "取色器", "Eyedropper" } },
            { "eyedropper.title", new[] { "取色器", "Eyedropper" } },
            { "eyedropper.hint", new[] { "单击取色，Esc 取消", "Click: pick · Esc: cancel" } },
            { "style.weight.label", new[] { "粗细", "Weight" } },
            { "style.weight.tip", new[] { "轮廓 / 线条粗细", "Outline / line weight" } },
            { "style.weight.super", new[] {
                "设置选中形状的轮廓粗细（线条的粗细），单位是磅。列表里没有想要的数值时，点“其他粗细…”自己输入。原来没有轮廓的形状会显示出轮廓。",
                "Sets the outline weight of the selected shapes (the thickness of lines), in points. Choose More Weights… to type a value that is not in the list. A shape that had no outline gets one." } },
            { "style.weight.more", new[] { "其他粗细…", "More Weights…" } },
            { "style.dash.label", new[] { "虚线", "Dashes" } },
            { "style.dash.tip", new[] { "轮廓 / 线条的虚线类型", "Outline / line dash type" } },
            { "style.dash.super", new[] {
                "把选中形状的轮廓（或线条）改成实线、圆点、方点、短划线等类型。",
                "Makes the outline of the selected shapes (or the line) solid, dotted, dashed and so on." } },
            { "dash.solid", new[] { "实线", "Solid" } },
            { "dash.rounddot", new[] { "圆点", "Round Dot" } },
            { "dash.squaredot", new[] { "方点", "Square Dot" } },
            { "dash.dash", new[] { "短划线", "Dash" } },
            { "dash.dashdot", new[] { "划线-点", "Dash Dot" } },
            { "dash.longdash", new[] { "长划线", "Long Dash" } },
            { "dash.longdashdot", new[] { "长划线-点", "Long Dash Dot" } },
            { "dash.longdashdotdot", new[] { "长划线-点-点", "Long Dash Dot Dot" } },
            { "style.cap.label", new[] { "线端", "Cap" } },
            { "style.cap.tip", new[] { "线端类型", "Line cap type" } },
            { "style.cap.super", new[] {
                "线条两端（以及虚线每一小段两端）的形状，就是“设置形状格式 → 线条 → 线端类型”那一项。\n平：正好在端点处截止；方：两端各多出半个线宽；圆：两端是半圆。\n\n只能用于普通幻灯片上的对象。插件要先临时存一份演示文稿的副本才能改这一项，文件很大时请稍等。",
                "The shape of a line's two ends (and of the ends of every dash): the Cap type setting under Format Shape > Line.\nFlat: stops exactly at the end point. Square: reaches half the line weight past it. Round: ends in a half circle.\n\nFor objects on a slide only. The add-in has to save a temporary copy of the presentation to change this, so very large files take a moment." } },
            { "cap.square", new[] { "方", "Square" } },
            { "cap.round", new[] { "圆", "Round" } },
            { "cap.flat", new[] { "平", "Flat" } },

            // ---- ribbon: corner radius and font
            { "grp.shape", new[] { "形状", "Shape" } },
            { "grp.text", new[] { "文字", "Text" } },
            { "corner.label", new[] { "圆角", "Corners" } },
            { "corner.tip", new[] { "圆角半径", "Corner radius" } },
            { "corner.super", new[] {
                "给选中的圆角矩形设置同一个圆角半径（磅）：点预览立即生效，大小不同的矩形圆角也一样大。只选了普通矩形时，会把它们变成圆角矩形。半径最大是所选矩形最短边的一半。列表里没有想要的数值时，点“其他半径…”自己输入。",
                "Gives the selected rounded rectangles one corner radius, in points: click a preview to apply it. Rectangles of different sizes get corners of the same size. When only plain rectangles are selected, they become rounded rectangles. The radius can be at most half the shortest side. Choose Custom Radius… to type a value that is not in the list." } },
            { "corner.more", new[] { "其他半径…", "Custom Radius…" } },
            { "corner.match.label", new[] { "匹配", "Match" } },
            { "corner.match.tip", new[] { "匹配圆角", "Match Corners" } },
            { "corner.match.super", new[] {
                "让选中的圆角矩形都用第一个圆角矩形的圆角：先单击作参照的那个，再按住 Shift 单击其他的。按实际半径（磅）匹配，所以宽的、窄的、旋转过的矩形，圆角看起来都一样大。之后拉伸了某个矩形，再点一次就行。",
                "Gives the selected rounded rectangles the corners of the first one: click the one to match, then Shift-click the others. The radius is matched in points, so wide, narrow and rotated rectangles all get corners of the same size. After stretching a rectangle, click again." } },
            { "corner.title", new[] { "圆角半径", "Corner radius" } },
            { "corner.caption", new[] { "半径（磅）", "Radius (points)" } },
            { "corner.hint", new[] { "请输入 0 到 {0} 之间的数值（最短边的一半）", "Enter a value from 0 to {0} (half the shortest side)" } },
            { "corner.select", new[] { "请先选中圆角矩形或矩形。", "Select rounded rectangles or rectangles first." } },
            { "corner.selecttwo", new[] {
                "请先单击作参照的圆角矩形，再按住 Shift 单击要匹配的其他圆角矩形。",
                "Click the rounded rectangle to match first, then Shift-click the other rounded rectangles." } },
            { "corner.limited", new[] {
                "所选矩形中最短的边只放得下 {1} 磅的圆角（不是 {0} 磅），所以都设成了 {1} 磅。",
                "The shortest side in the selection only fits a radius of {1} pt (not {0} pt), so all of them now have {1} pt." } },
            { "shapesize.label", new[] { "宽高", "Size" } },
            { "shapesize.tip", new[] { "宽度和高度", "Width and Height" } },
            { "shapesize.super", new[] {
                "设置选中对象的宽度和高度（厘米），边输入边在幻灯片上预览，按“确定”保留，按“取消”或 Esc 还原。锁定比例时改一个，另一个按比例跟着变；也可以输入百分比（如 50%）按比例缩放。选了多个对象时，只有改过的那一项会用到全部对象上；也可以点“以宽为准”“以高为准”或“宽高都一致”，让其他对象对上第一个选中的。左上角位置不变。↑ ↓ 键每次 0.1 厘米，按住 Shift 每次 1 厘米。",
                "Sets the width and height of the selected objects, in centimetres, previewed on the slide as you type: OK keeps it, Cancel or Esc puts everything back. With the proportions locked, the other side follows; a percentage (such as 50%) scales by itself. With several objects selected, only the side you changed is applied to all of them; or press Same Width, Same Height or Same Size to have the others match the first object selected. The top-left corner stays where it is. Up and Down step 0.1 cm, 1 cm with Shift." } },
            { "shapesize.title", new[] { "宽高", "Width and height" } },
            { "shapesize.width", new[] { "宽度（厘米）", "Width (cm)" } },
            { "shapesize.height", new[] { "高度（厘米）", "Height (cm)" } },
            { "shapesize.lock", new[] { "锁定比例（改一个，另一个跟着变）", "Lock the proportions (change one, the other follows)" } },
            { "shapesize.current", new[] { "现在是 {0} × {1} 厘米", "Now {0} × {1} cm" } },
            { "shapesize.current.many", new[] { "选中了 {0} 个对象，第一个是 {1} × {2} 厘米", "{0} objects selected; the first is {1} × {2} cm" } },
            { "shapesize.hint", new[] { "左上角位置不变", "The top-left corner stays where it is" } },
            { "shapesize.hint.many", new[] { "改过的那一项用到所有对象上，另一项各自不变", "The side you change goes to every object; the other stays as it is" } },
            { "shapesize.hint.many.lock", new[] { "每个对象按各自的比例变化", "Each object keeps its own proportions" } },
            { "shapesize.lock.short", new[] { "锁定比例", "Lock Proportions" } },
            { "shapesize.same.width", new[] { "以宽为准", "Same Width" } },
            { "shapesize.same.height", new[] { "以高为准", "Same Height" } },
            { "shapesize.same.size", new[] { "宽高都一致", "Same Size" } },
            { "shapesize.same.width.tip", new[] {
                "其他对象和第一个一样宽：锁定比例时高度按各自的比例变，不锁定时高度不变。再点一次取消。",
                "The others as wide as the first one: with the proportions locked their heights follow, else they stay. Press again to let go." } },
            { "shapesize.same.height.tip", new[] {
                "其他对象和第一个一样高：锁定比例时宽度按各自的比例变，不锁定时宽度不变。再点一次取消。",
                "The others as high as the first one: with the proportions locked their widths follow, else they stay. Press again to let go." } },
            { "shapesize.same.size.tip", new[] {
                "其他对象的宽和高都和第一个一样，不管比例。再点一次取消。",
                "The others as wide and as high as the first one, whatever their proportions. Press again to let go." } },
            { "shapesize.hint.same.width", new[] { "其他对象和第一个一样宽，高度不变", "The others as wide as the first; heights stay" } },
            { "shapesize.hint.same.width.lock", new[] { "其他对象和第一个一样宽，高度按各自的比例", "The others as wide as the first, keeping their proportions" } },
            { "shapesize.hint.same.height", new[] { "其他对象和第一个一样高，宽度不变", "The others as high as the first; widths stay" } },
            { "shapesize.hint.same.height.lock", new[] { "其他对象和第一个一样高，宽度按各自的比例", "The others as high as the first, keeping their proportions" } },
            { "shapesize.hint.same.size", new[] { "其他对象的宽和高都和第一个一样（比例可能会变）", "The others as large as the first (proportions may change)" } },
            { "shapesize.invalid", new[] { "请输入 0.01 到 1422 厘米之间的长度，或者百分比", "Enter a length from 0.01 to 1422 cm, or a percentage" } },
            { "shapesize.note", new[] { "也可以输入 50%、85 毫米、36 磅；↑ ↓ 键每次 0.1 厘米", "Also 50%, 85 mm or 36 pt; Up and Down step 0.1 cm" } },
            { "shapesize.skipped", new[] {
                "有 {0} 个对象没有改：它们是直线，宽度或高度为 0，没法按比例换算。",
                "{0} objects were left as they were: they are straight lines, whose width or height is 0, so they cannot be scaled by their proportions." } },
            { "unify.label", new[] { "统一", "Same" } },
            { "unify.tip", new[] { "统一大小", "Same Size" } },
            { "unify.super", new[] {
                "让选中的对象和第一个选中的一样大：先单击作参照的那个，再按住 Shift 单击其他的。可以宽和高都相同（比例会变），也可以只让宽度或高度相同并保持各自的比例，或者只改宽度、只改高度。左上角位置不变，一次 Ctrl+Z 撤销。",
                "Makes the selected objects as large as the first one: click the one to match, then Shift-click the others. Choose the same width and height (proportions may change), the same width or height keeping each object's proportions, or only the width or only the height. The top-left corners stay where they are; one Ctrl+Z undoes it." } },
            { "unify.both", new[] { "宽和高都相同", "Same Width and Height" } },
            { "unify.widthratio", new[] { "宽度相同，保持比例", "Same Width, Keep Proportions" } },
            { "unify.heightratio", new[] { "高度相同，保持比例", "Same Height, Keep Proportions" } },
            { "unify.width", new[] { "只改宽度", "Same Width Only" } },
            { "unify.height", new[] { "只改高度", "Same Height Only" } },
            { "unify.title", new[] { "统一大小", "Same size" } },
            { "unify.selecttwo", new[] {
                "请先单击作参照的对象，再按住 Shift 单击要统一大小的其他对象。",
                "Click the object to match first, then Shift-click the other objects." } },
            { "unify.noref", new[] {
                "第一个选中的对象宽度或高度为 0（比如一条直线），没法以它为准。请先单击别的对象作参照。",
                "The first object selected has no width or no height (a straight line, say), so it cannot be matched. Click another object first." } },
            { "font.label", new[] { "字体", "Font" } },
            { "font.super", new[] {
                "按名称搜索字体，单击即可用到选中的文字上；中文名、英文名都能搜，比如“雅黑”或“YaHei”。每个字体名都用它自己的字形显示，最近用过的排在最前面。\n\n和 PowerPoint 的字体框一样：选中文字体时，中文和英文一起改；选英文字体时只改英文和数字，中文保持原来的字体。所以通常先选中文字体，再选英文字体。",
                "Search fonts by name and click one to apply it to the selected text; Chinese and English names both work. Every name is shown in its own typeface, and the fonts used lately come first.\n\nAs in PowerPoint's own font box, a Chinese font changes all of the text, while a Latin font changes only the letters and digits and leaves Chinese characters in their font. So choose the Chinese font first, then the Latin one." } },
            { "font.search", new[] { "搜索字体", "Search fonts" } },
            { "font.recent", new[] { "最近使用", "Recently used" } },
            { "font.all", new[] { "全部字体", "All fonts" } },
            { "font.loading", new[] { "正在读取字体…", "Loading fonts…" } },
            { "font.empty", new[] { "没有找到这个字体", "No font matches" } },
            { "font.unavailable", new[] { "读不到本机的字体，请用下面的“更多字体设置…”", "Fonts could not be read. Use More Font Settings… below." } },
            { "font.more", new[] { "更多字体设置…", "More Font Settings…" } },
            { "font.select", new[] { "请先选中文字、文本框、形状或表格。", "Select text, a text box, a shape or a table first." } },
            { "fontsize.label", new[] { "字号", "Size" } },
            { "globalfont.label", new[] { "全局字体", "All Fonts" } },
            { "globalfont.tip", new[] { "全局字体", "Presentation Fonts" } },
            { "globalfont.super", new[] {
                "给演示文稿统一设置西文字体和中文字体，可以选第几页到第几页（比如跳过标题页和结尾页）。选全部页时，主题的标题和正文字体也换成它们，母版、版式和备注里的文字一起改，之后新加的文字也用它们；只选一部分页时，主题和母版不变，只改这些页和它们备注里的文字。组合、表格和 SmartArt 里的文字也会改；符号字体和公式字体不变，图表保留自己的字体。一次 Ctrl+Z 撤销。",
                "One Latin font and one Chinese font for the presentation, from one slide to another (to leave out the title and closing slides, say). For all the slides the theme's heading and body fonts become them, the masters, layouts and notes change too, and new text takes them as well; for some of the slides the theme and masters stay and only the text of those slides and their notes changes. Text in groups, tables and SmartArt changes too; symbol and maths fonts stay, and charts keep their own fonts. One Ctrl+Z undoes it." } },
            { "globalfont.title", new[] { "全局字体", "Presentation fonts" } },
            { "globalfont.latin", new[] { "西文字体", "Latin text font" } },
            { "globalfont.asian", new[] { "中文字体", "Asian text font" } },
            { "globalfont.cue", new[] { "输入或选择字体", "Type or choose a font" } },
            { "globalfont.nomatch", new[] { "没有装这个字体（输入的名字照样能用）", "Not installed (the name typed can still be used)" } },
            { "globalfont.range", new[] { "幻灯片", "Slides" } },
            { "globalfont.to", new[] { "到", "to" } },
            { "globalfont.count", new[] { "页（共 {0} 页）", "(of {0})" } },
            { "globalfont.first", new[] { "从第几页", "First slide" } },
            { "globalfont.last", new[] { "到第几页", "Last slide" } },
            { "globalfont.hint.all", new[] { "全部页：连同主题、母版和备注一起改", "All slides: the theme, masters and notes too" } },
            { "globalfont.hint.some", new[] { "只改第 {0}–{1} 页和它们的备注，主题和母版不变", "Only slides {0}–{1} and their notes; the theme stays" } },
            { "globalfont.hint.one", new[] { "只改第 {0} 页和它的备注，主题和母版不变", "Only slide {0} and its notes; the theme stays" } },
            { "globalfont.invalid", new[] { "请输入 1 到 {0} 的页码，前一个不能大于后一个", "Enter slides from 1 to {0}, the first not after the last" } },
            { "globalfont.nopres", new[] { "请先打开一个演示文稿。", "Open a presentation first." } },
            { "fontstep.grow", new[] { "增大字号", "Increase Font Size" } },
            { "fontstep.shrink", new[] { "减小字号", "Decrease Font Size" } },
            { "fontstep.grow.super", new[] {
                "选中的文字大一号，和 PowerPoint 字号列表的下一档一样（8 到 96 磅，再往上每次大十分之一）。可以选中一段文字、文本框、形状、表格或组合；字号不一样的文字各自大一号。",
                "Makes the selected text one size larger: the next size in PowerPoint's list (8 to 96 pt; above that a tenth larger each time). Select some text, text boxes, shapes, tables or groups; text of different sizes each grows from its own size." } },
            { "fontstep.shrink.super", new[] {
                "选中的文字小一号，和 PowerPoint 字号列表的上一档一样（96 到 8 磅，8 磅以下每次小 1 磅，最小 1 磅）。可以选中一段文字、文本框、形状、表格或组合；字号不一样的文字各自小一号。",
                "Makes the selected text one size smaller: the previous size in PowerPoint's list (96 down to 8 pt; below that a point at a time, down to 1 pt). Select some text, text boxes, shapes, tables or groups; text of different sizes each shrinks from its own size." } },
            { "fontsize.super", new[] {
                "设置选中文字的字号（磅）：点数字立即生效。只改大小，粗细、颜色等其他格式不变。列表里没有想要的数值时，点“其他字号…”自己输入。",
                "Sets the size of the selected text, in points: click a number to apply it. Only the size changes; bold, color and the rest stay as they are. Choose More Sizes… to type a value that is not in the list." } },
            { "fontsize.more", new[] { "其他字号…", "More Sizes…" } },
            { "fontsize.title", new[] { "字号", "Font size" } },
            { "fontsize.caption", new[] { "字号（磅）", "Size (points)" } },
            { "fontsize.hint", new[] { "请输入 1 到 4000 之间的数值，例如 10.5", "Enter a value from 1 to 4000, for example 10.5" } },

            // ---- ribbon: matrix layout and cut
            { "grp.matrix", new[] { "矩阵", "Matrix" } },
            { "matrix.layout.label", new[] { "矩阵布局", "Matrix Layout" } },
            { "matrix.layout.tip", new[] { "把选中的对象排成几行几列", "Arrange the selected objects in rows and columns" } },
            { "matrix.layout.super", new[] {
                "把选中的几个对象排成矩阵：填横向个数、纵向个数，以及横向、纵向间距（厘米）。改数值时幻灯片上会跟着变，点“取消”恢复原样。\n\n每一列和它里面最宽的对象一样宽，每一行和最高的对象一样高，对象在各自的格子里居中；间距是列与列、行与行之间的空隙。矩阵从这些对象原来占据范围的左上角开始排，默认按选中的先后顺序填。",
                "Arranges the selected objects as a matrix: how many across, how many down, and the horizontal and vertical gaps (in centimetres). The slide follows while you change the values; Cancel puts everything back.\n\nA column is as wide as its widest object and a row as high as its highest; each object sits in the middle of its cell, and the gaps are the space between columns and between rows. The matrix starts at the top left corner of the area the objects occupied and is filled in the order you selected them." } },
            { "matrix.cut.label", new[] { "矩阵裁剪", "Matrix Cut" } },
            { "matrix.cut.tip", new[] { "把一张图片或一个形状切成几行几列的小块", "Cut one picture or one shape into rows and columns of pieces" } },
            { "matrix.cut.super", new[] {
                "把选中的一张图片或一个封闭形状，按横向个数 × 纵向个数切成小块，每块都是独立的对象，拼在一起和原来一样。切完后小块处于选中状态，可以接着用“矩阵布局”拉开间距。\n\n图片的每一块仍然是图片（共用同一份图像，文件不会变大）。形状是用“相交”切出来的：保留填充和轮廓，形状没覆盖到的格子不会产生小块，形状上的文字切不开会被去掉。一次 Ctrl+Z 可以撤回。",
                "Cuts the selected picture or closed shape into pieces, so many across by so many down. Each piece is an object of its own, and together they look like the original. The pieces are selected afterwards, so Matrix Layout can spread them apart.\n\nEach piece of a picture is still a picture (they share one image, so the file does not grow). A shape is cut with Intersect: fill and outline are kept, cells the shape does not reach give no piece, and text on the shape cannot be cut and is left out. One Ctrl+Z takes it back." } },

            // ---- ribbon: 3-D
            { "grp.threed", new[] { "3D", "3D" } },
            { "spin.x.label", new[] { "X 自转", "Turn X" } },
            { "spin.y.label", new[] { "Y 自转", "Turn Y" } },
            { "spin.z.label", new[] { "Z 自转", "Turn Z" } },
            { "spin.x.tip", new[] { "绕自己的竖轴转（X）", "Turn about its own vertical axis (X)" } },
            { "spin.y.tip", new[] { "绕自己的横轴转（Y）", "Turn about its own horizontal axis (Y)" } },
            { "spin.z.tip", new[] { "在自己的平面里转（Z）", "Turn in its own plane (Z)" } },
            { "spin.x.neg", new[] { "X 向左转", "Turn X Left" } },
            { "spin.x.pos", new[] { "X 向右转", "Turn X Right" } },
            { "spin.y.neg", new[] { "Y 向上转", "Turn Y Up" } },
            { "spin.y.pos", new[] { "Y 向下转", "Turn Y Down" } },
            { "spin.z.neg", new[] { "Z 逆时针转", "Turn Z Anticlockwise" } },
            { "spin.z.pos", new[] { "Z 顺时针转", "Turn Z Clockwise" } },
            { "spin.x.super", new[] {
                "让选中的对象绕它自己的竖轴转一个步长：左边的按钮让正面向左转，右边的向右转。对象正对屏幕时，和改 PowerPoint 三维旋转里的“X 旋转”一样。" + SpinRefZh,
                "Turns the selected objects about their own vertical axis by one step: the left button turns the face to the left, the right one to the right. For an object that faces you, this is what PowerPoint's X Rotation does." + SpinRefEn } },
            { "spin.y.super", new[] {
                "让选中的对象绕它自己的横轴转一个步长：左边的按钮让正面向上转，右边的向下转。对象正对屏幕时，和改 PowerPoint 三维旋转里的“Y 旋转”一样。" + SpinRefZh,
                "Turns the selected objects about their own horizontal axis by one step: the left button turns the face up, the right one down. For an object that faces you, this is what PowerPoint's Y Rotation does." + SpinRefEn } },
            { "spin.z.super", new[] {
                "让选中的对象在它自己的平面里转一个步长（像转盘一样）：左边的按钮逆时针转，右边的顺时针转。对象正对屏幕时，和改 PowerPoint 三维旋转里的“Z 旋转”一样。" + SpinRefZh,
                "Turns the selected objects round in their own plane by one step (like a turntable): the left button anticlockwise, the right one clockwise. For an object that faces you, this is what PowerPoint's Z Rotation does." + SpinRefEn } },
            { "spin.step.label", new[] { "步长", "Step" } },
            { "spin.step.tip", new[] { "每次转多少度", "Degrees per click" } },
            { "spin.step.super", new[] {
                "X / Y / Z 自转每点一次转的角度，现在是 {0}°。列表里没有想要的，点“其他度数…”自己输入。",
                "How far one click of a turning button turns: now {0}°. For an angle that is not in the list, choose Other Angle…" } },
            { "spin.step.more", new[] { "其他度数…", "Other Angle…" } },
            { "spin.step.title", new[] { "步长", "Step" } },
            { "spin.step.caption", new[] { "每次转的角度（度）", "Degrees per click" } },
            { "spin.step.hint", new[] { "请输入 0.1 到 180 之间的角度，例如 7.5", "Enter an angle from 0.1 to 180, for example 7.5" } },
            { "spin.title", new[] { "三维自转", "3-D turn" } },
            { "spin.skipped", new[] {
                "有 {0} 个对象没有转：PowerPoint 不能给它们三维旋转（比如表格）。",
                "{0} objects were not turned: PowerPoint cannot turn them in 3-D (tables, for example)." } },
            { "depth.label", new[] { "厚度", "Thickness" } },
            { "depth.tip", new[] { "三维厚度", "3-D thickness" } },
            { "depth.super", new[] {
                "设置选中对象的三维厚度，也就是 PowerPoint 三维格式里的“深度”：正面不动，往后加厚（在“其他厚度…”里可以改成底面不动、向上加厚）。0 表示去掉厚度。\n\n正对着屏幕、没有转过的对象看不出厚度，先用 X 或 Y 自转转一下。选了组合时，组合里的每个对象都改。",
                "Sets the 3-D thickness of the selected objects, PowerPoint's Depth: the face stays and the object gets thicker behind it (More Thickness… can keep the bottom instead and raise the face). 0 takes the thickness away.\n\nAn object that faces you straight on shows no thickness: turn it with Turn X or Turn Y first. For a group, every object in it changes." } },
            { "depth.more", new[] { "其他厚度…", "More Thickness…" } },
            { "depth.title", new[] { "厚度", "Thickness" } },
            { "depth.caption", new[] { "厚度（磅）", "Thickness (pt)" } },
            { "depth.current", new[] { "现在厚 {0} 磅", "Now {0} pt thick" } },
            { "depth.current.many", new[] { "选中了 {0} 个对象，厚 {1} ～ {2} 磅", "{0} objects selected, {1} to {2} pt thick" } },
            { "depth.current.same", new[] { "选中了 {0} 个对象，都厚 {1} 磅", "{0} objects selected, all {1} pt thick" } },
            { "depth.check", new[] { "底面不动，向上加厚", "Keep the bottom, raise the face" } },
            { "depth.hint", new[] { "输入 0 去掉厚度", "0 takes the thickness away" } },
            { "depth.hint.many", new[] { "所有对象都用这个厚度；50% 表示各自减半", "Every object gets this thickness; 50% halves each" } },
            { "depth.invalid", new[] { "请输入 0 到 9600 磅之间的厚度，或者百分比", "Enter a thickness from 0 to 9600 pt, or a percentage" } },
            { "threed.note", new[] { "也可以输入 2 毫米、0.5 厘米；↑ ↓ 每次 1 磅", "Also 2 mm or 0.5 cm; Up and Down step 1 pt" } },
            { "threed.flat", new[] { "正对屏幕的对象看不出变化，先用 X 或 Y 自转转一下", "Straight on this cannot be seen: use Turn X or Y first" } },
            { "height.label", new[] { "高度", "Height" } },
            { "height.tip", new[] { "距地面高度", "Distance from ground" } },
            { "height.super", new[] {
                "选中对象在三维空间里的高度，也就是 PowerPoint 三维旋转里的“距地面高度”：上表面离地面多高。厚度从上表面往下长，下表面距地面 = 高度 − 厚度（有棱台时再减去棱台深度）。它沿对象自己的法线方向，跟着对象一起转。几个对象要一层压一层时，用“依次叠放”。",
                "How high the selected objects stand in 3-D, PowerPoint's Distance from Ground: how far the top is from the ground. The thickness grows down from the top, so the bottom is the height minus the thickness (and the bevels). It goes along the object's own normal and turns with it. To put objects one on top of the other, use Stack." } },
            { "height.set", new[] { "设置高度…", "Set Height…" } },
            { "height.set.super", new[] {
                "输入选中对象的距地面高度（磅），边输入边在幻灯片上预览。选了多个对象时，第一个选中的对象到这个高度，其他对象跟着移动同样的距离，相对高度不变。",
                "Type how high the selected objects stand, in points, previewed on the slide as you type. With several objects selected, the first one selected goes to this height and the others move as far, so their heights relative to each other stay." } },
            { "height.centre", new[] { "中心放到地面", "Centre on Ground" } },
            { "height.centre.super", new[] {
                "把选中对象的厚度中点（上表面和下表面的正中间）放到地面上，各对象的相对高度不变。PowerPoint 的三维旋转是绕地面上的那一点转的，所以这样放好以后，X / Y / Z 自转都是绕物体中心原地转，选框也不再移动。\n\n正对屏幕时看不出变化；已经转过的对象，位置会补偿一次，画面保持不动。高度数值会整体平移，比如厚 100 磅、原来上表面在 0 的立方体，会变成上表面 50 磅、下表面 −50 磅。",
                "Puts the middle of the selected objects' thickness (halfway between the top and the bottom) on the ground, keeping their heights relative to each other. PowerPoint's 3-D rotation turns about that point on the ground, so afterwards Turn X / Y / Z turn the object in place about its middle, and its selection box stays where it is.\n\nFacing you, nothing shows; an object already turned is moved back once so that it stays where it is drawn. The heights all move by as much: a cube 100 pt thick with its top at 0 gets its top at 50 pt and its bottom at −50 pt." } },
            { "height.stack", new[] { "依次叠放", "Stack" } },
            { "height.stack.super", new[] {
                "让选中的对象一层压一层：按现在从下到上的顺序（一样高时按选中的先后），每个对象的底面贴在下面一个的顶面上，最下面的不动。同时把高的对象排到前面，让它挡住低的。改过厚度以后再点一次，就又贴紧了。",
                "Puts the selected objects one on top of the other: in the order they are in from the bottom up (objects at the same height in the order you selected them), each one's bottom on the top of the one below; the lowest stays. The higher ones are also put in front, so that they cover the lower ones. Click it again after changing a thickness and they touch again." } },
            { "height.stackgap", new[] { "叠放并留间距…", "Stack with Gaps…" } },
            { "height.stackgap.super", new[] {
                "和“依次叠放”一样，但层与层之间留出你输入的间距（磅），边输入边预览，适合做分层的爆炸图。",
                "Like Stack, with the gap you type (in points) between the layers, previewed as you type: for exploded views of layers." } },
            { "height.same", new[] { "统一高度", "Same Height" } },
            { "height.same.super", new[] {
                "所有选中的对象都放到第一个选中的对象的高度。",
                "Puts every selected object at the height of the first one selected." } },
            { "height.order", new[] { "按高度排前后", "Order by Height" } },
            { "height.order.super", new[] {
                "按离你的远近重新排列选中对象的前后次序：近的（通常是高的）在前面。PowerPoint 按前后次序一个个画三维对象，不管谁离得近，所以叠在一起的对象要这样排才对。只在选中的对象之间调换，其他对象的位置不变。",
                "Reorders the selected objects by how near they are to you: the nearest (usually the highest) in front. PowerPoint draws 3-D objects one after the other in their stacking order, whichever is nearer, so objects on top of each other only look right in this order. Only the selected objects change places among themselves; other shapes keep theirs." } },
            { "height.title", new[] { "高度", "Height" } },
            { "height.caption", new[] { "上表面距地面（磅）", "Top from the ground (pt)" } },
            { "height.current", new[] { "现在上表面距地面 {0} 磅，下表面 {1} 磅", "Now the top is {0} pt from the ground, the bottom {1} pt" } },
            { "height.current.many", new[] { "{0} 个对象，上表面高 {1} ～ {2} 磅，第一个 {3} 磅", "{0} objects, tops {1} to {2} pt high; the first {3} pt" } },
            { "height.current.same", new[] { "选中了 {0} 个对象，上表面都距地面 {1} 磅", "{0} objects selected, all with the top {1} pt from the ground" } },
            { "faces.top", new[] { "上表面 {0} 磅", "Top {0} pt" } },
            { "faces.bottom", new[] { "下表面 {0} 磅", "Bottom {0} pt" } },
            { "faces.first", new[] { "第一个对象：", "The first object:" } },
            { "height.hint", new[] { "沿对象自己的法线移动，可以是负数", "Along the object's own normal; may be negative" } },
            { "height.hint.many", new[] { "其他对象跟着一起移动，相对高度不变", "The others move with it, keeping their heights apart" } },
            { "height.invalid", new[] { "请输入 -2880 到 2880 磅之间的高度", "Enter a height from -2880 to 2880 pt" } },
            { "stack.title", new[] { "叠放并留间距", "Stack with gaps" } },
            { "stack.caption", new[] { "层与层之间的间距（磅）", "Gap between the layers (pt)" } },
            { "stack.current", new[] { "选中了 {0} 个对象，按现在从下到上的顺序叠放", "{0} objects, stacked in the order they are in now" } },
            { "stack.hint", new[] { "最下面的不动；0 就是贴紧", "The lowest stays; 0 makes them touch" } },
            { "stack.invalid", new[] { "请输入 -2880 到 2880 磅之间的间距", "Enter a gap from -2880 to 2880 pt" } },
            { "height.selecttwo", new[] {
                "请至少选择 2 个对象（组合里的每个对象也算一个）。",
                "Select at least 2 objects (each object in a group counts)." } },

            // ---- ribbon: slide size
            { "grp.slide", new[] { "幻灯片", "Slide" } },
            { "scroll.label", new[] { "连续翻页", "Continuous Scroll" } },
            { "scroll.tip", new[] { "像 PDF 一样连续滚动幻灯片", "Scroll through the slides like a PDF" } },
            { "scroll.super", new[] {
                "打开后，在幻灯片编辑区滚动鼠标滚轮，各页像 PDF 阅读器的连续模式一样连成一条平滑移动，上一页的底部和下一页的顶部同时看得到；哪页越过中线，哪页就成为当前页。松开滚轮后停在这一页，可以直接编辑。\n\n按住 Ctrl 滚动仍是缩放。滚动的过程中看到的是各页的图像，停下来后才是 PowerPoint 真正可编辑的页面。这是试验功能，再点一次关闭。",
                "When on, the wheel over the slide pane moves the slides smoothly one under the other, as in a PDF reader's continuous mode: the bottom of one slide and the top of the next show together, and the slide across the middle line becomes the current one. When the wheel stops, that slide is ready for editing.\n\nCtrl with the wheel still zooms. While scrolling you see pictures of the slides; once it stops it is PowerPoint's own pane again. An experiment: click again to turn it off." } },
            { "size.label", new[] { "设置尺寸", "Slide Size" } },
            { "size.tip", new[] { "设置幻灯片尺寸（厘米）", "Set the slide size (in centimetres)" } },
            { "size.super", new[] {
                "按厘米设置幻灯片的宽度和高度。已经做好的内容会按“确保适合”的方式自动等比缩放并保持居中：按宽、高两个比例里较小的那个缩放，原来在页面里的内容不会跑到页面外。\n\n位置、大小、字号、文字边距和段落间距一起缩放；线条粗细和阴影等效果保持不变（和 PowerPoint 一样）。一次 Ctrl+Z 可以撤回。",
                "Sets the width and height of the slides in centimetres. What is already on them is scaled to fit and stays centred, as with PowerPoint's Ensure Fit: by the smaller of the two ratios, so that nothing that was on the slide ends up off it.\n\nPosition, size, font sizes, text margins and paragraph spacing are scaled together; line weights and effects such as shadows keep their size (as in PowerPoint). One Ctrl+Z takes it back." } },

            // ---- ribbon: file tools
            { "grp.file", new[] { "文件", "File" } },
            { "slim.label", new[] { "PPT 瘦身", "Slim Down" } },
            { "slim.tip", new[] { "压缩图片，另存一份更小的演示文稿", "Compress the pictures into a smaller copy of the presentation" } },
            { "slim.super", new[] {
                "把演示文稿里的图片缩小到够用的分辨率并重新压缩，另存成一份更小的新文件，原文件不会被改动。\n\n可以选分辨率上限和图片质量，先看能省多少，满意了再保存。矢量图、动图和音视频不处理。",
                "Shrinks the pictures in the presentation to the resolution they need, compresses them again and saves the result as a new, smaller file. The original is not changed.\n\nChoose a resolution limit and a picture quality, see how much it saves, and save when you like the result. Vector images, animated GIFs, video and audio are left as they are." } },

            // ---- ribbon and pane: symbol library
            { "grp.library", new[] { "组件库", "Symbols" } },
            { "lib.label", new[] { "组件面板", "Symbol Library" } },
            { "lib.tip", new[] { "电路等示意图的元件，单击插入可编辑的矢量图形", "Symbols for schematics: click one to put it on the slide as editable shapes" } },
            { "lib.super", new[] {
                "在窗口右侧打开组件库：电阻、电容、电感、电源、二极管、三极管、MOS 管、运放、逻辑门、触发器、滤波器、混频器、天线等，按 IEEE / IEC / 国标的标准画法绘制。\n\n单击元件，就插入到当前幻灯片中央。插入的是 PowerPoint 自己的形状（组合），可以改颜色和线宽、缩放、取消组合后逐点编辑，导出 PDF / SVG 时仍是矢量。线宽和大小在面板底部选，同一套图里保持一致。一次 Ctrl+Z 可以撤销。",
                "Opens the symbol library on the right of the window: resistors, capacitors, inductors, sources, diodes, transistors, MOSFETs, op-amps, logic gates, flip-flops, filters, mixers, antennas and more, drawn the standard way (IEEE / IEC).\n\nClick a symbol to put it in the middle of the slide. It is made of PowerPoint's own shapes, grouped: recolour it, change its lines, resize it, or ungroup it and edit it point by point; it stays vector graphics when exported to PDF or SVG. Choose the line weight and size at the bottom of the pane, so a figure stays consistent. One Ctrl+Z takes it back." } },
            { "lib.title", new[] { "组件库", "Symbol Library" } },
            { "lib.search", new[] { "搜索元件，如 电阻、NMOS、滤波器", "Search, e.g. resistor, NMOS, filter" } },
            { "lib.cat.all", new[] { "全部", "All" } },
            { "lib.cat.passive", new[] { "基本元件", "Passive" } },
            { "lib.cat.sources", new[] { "电源与测量", "Sources and meters" } },
            { "lib.cat.semi", new[] { "半导体", "Semiconductors" } },
            { "lib.cat.logic", new[] { "数字逻辑", "Logic" } },
            { "lib.cat.signal", new[] { "射频与信号", "RF and signals" } },
            { "lib.weight", new[] { "线宽（磅）", "Line (pt)" } },
            { "lib.weight.tip", new[] { "插入的元件用多粗的线。同一张图里的元件最好用同一种线宽。", "How thick the lines of the symbols you put in are. Keep one weight for one figure." } },
            { "lib.scale", new[] { "大小", "Size" } },
            { "lib.scale.small", new[] { "小", "S" } },
            { "lib.scale.medium", new[] { "中", "M" } },
            { "lib.scale.large", new[] { "大", "L" } },
            { "lib.scale.tip", new[] { "中：两端元件（电阻、电容等）连引线长 2.1 厘米；小是它的 0.75 倍，大是 1.5 倍。", "M: a two-terminal part (resistor, capacitor…) is 2.1 cm long with its leads; S is 0.75 times that, L 1.5 times." } },
            { "lib.hint", new[] { "单击元件，插入到当前幻灯片中央", "Click a symbol to put it in the middle of the slide" } },
            { "lib.tip.click", new[] { "单击插入到幻灯片", "Click to put it on the slide" } },
            { "lib.inserted", new[] { "已插入：{0}（Ctrl+Z 可撤销）", "Put in: {0} (Ctrl+Z takes it back)" } },
            { "lib.empty", new[] { "没有找到这个元件。换个说法试试，比如“电阻”“R”“MOS”。", "No symbol matches. Try another word, such as resistor, R or MOS." } },
            { "lib.err.nowindow", new[] { "请先打开一个演示文稿。", "Open a presentation first." } },
            { "lib.err.noslide", new[] { "请在普通视图里选中一张幻灯片，再点元件。", "Select a slide in Normal view, then click the symbol." } },
            { "lib.err.other", new[] { "插入失败：{0}", "Could not put it in: {0}" } },

            // ---- ribbon: about and updating
            { "grp.about", new[] { "关于", "About" } },
            { "about.label", new[] { "关于插件", "About" } },
            { "about.tip", new[] { "版本、检查更新、作者、主页和许可证", "Version, updates, author, home page and licence" } },
            { "about.super", new[] {
                "Litchi PPT Tool 的版本、作者、GitHub 主页和许可证（MIT，免费开源）。\n\n点窗口里的“检查更新”向 GitHub 查询最新版本；有新版本时点“下载并安装”：安装包下载后会核对 GitHub 公布的 SHA-256 和版本号，然后打开安装程序，保存并关闭 PowerPoint 后自动升级到原来的位置，设置会保留。只在点按钮时联网，不发送任何个人信息。",
                "The version of Litchi PPT Tool, its author, GitHub home page and licence (MIT: free and open source).\n\nClick Check for Updates in the window to ask GitHub for the newest version; when there is one, click Download and Install: the installer is downloaded, checked against the SHA-256 and the version GitHub gives, and started; once you save your work and close PowerPoint, it upgrades the add-in where it is installed, keeping your settings. It goes online only when you click, and sends nothing about you." } },

            { "toobject.label", new[] { "对齐到对象", "Align to Object" } },
            { "toobject.super", new[] {
                "打开后，对齐和分布以第一个选中的对象为参照，它本身不动。先单击作为参照的对象，再按住 Shift 或 Ctrl 单击其他对象，然后点对齐或分布按钮。分布时，其他对象在参照对象的范围内等距排开，适合把几个对象均匀地放进一个框里。",
                "When on, aligning and distributing use the first object you select as the reference, and that object does not move. Click the reference object first, Shift- or Ctrl-click the others, then click an align or distribute button. Distributing spreads the other objects evenly inside the reference object, which is handy for placing items evenly in a box." } },

            // ---- dialogs
            { "title", new[] { "Litchi PPT Tool", "Litchi PPT Tool" } },
            { "dlg.pdf", new[] { "导出选中内容为 PDF", "Export selection as PDF" } },
            { "dlg.svg", new[] { "导出选中内容为 SVG", "Export selection as SVG" } },
            { "dlg.img", new[] { "导出选中内容为图片", "Export selection as image" } },
            { "filter.pdf", new[] { "PDF 文件 (*.pdf)|*.pdf", "PDF file (*.pdf)|*.pdf" } },
            { "filter.svg", new[] { "SVG 矢量图 (*.svg)|*.svg", "SVG vector image (*.svg)|*.svg" } },
            { "filter.img", new[] { "PNG 图片 (*.png)|*.png|JPEG 图片 (*.jpg)|*.jpg", "PNG image (*.png)|*.png|JPEG image (*.jpg)|*.jpg" } },
            { "name.selection", new[] { "选区", "selection" } },

            // ---- messages
            { "msg.nowindow", new[] {
                "请先打开一个演示文稿，并在普通编辑视图中选中要导出的对象。\n（受保护的视图、放映视图下无法导出。）",
                "Open a presentation and select the objects to export in the normal editing view.\n(Exporting is not available in Protected View or during a slide show.)" } },
            { "msg.noselection", new[] {
                "请先在幻灯片上选中要导出的对象。\n可以按住 Shift / Ctrl 逐个点选，或用鼠标拖出选框一次选中多个。",
                "Select the objects to export on the slide first.\nShift- or Ctrl-click to pick several, or drag a selection box around them." } },
            { "msg.pdfneedsslide", new[] {
                "导出 PDF 需要在普通视图中选中幻灯片上的对象。\n（母版、版式、备注页中的对象请改用“导出 SVG”或“导出图片”。）",
                "PDF export needs objects selected on a slide in the normal view.\n(For objects on a master, layout or notes page use Export SVG or Export Image instead.)" } },
            { "msg.failed", new[] { "导出失败：\n{0}", "Export failed:\n{0}" } },
            { "msg.locked", new[] {
                "\n\n如果目标文件正被其他程序打开（例如 PDF 阅读器或看图软件），请先关闭它再导出。",
                "\n\nIf the target file is open in another program (a PDF reader or image viewer, for example), close it and try again." } },
            { "title.align", new[] { "对齐", "Align" } },
            { "msg.align.nowindow", new[] {
                "请先打开一个演示文稿，并在普通编辑视图中选中要对齐的对象。",
                "Open a presentation and select the objects to align in the normal editing view." } },
            { "msg.align.noselection", new[] {
                "请先选中要对齐的对象。\n可以按住 Shift / Ctrl 逐个点选，或用鼠标拖出选框一次选中多个。",
                "Select the objects to align first.\nShift- or Ctrl-click to pick several, or drag a selection box around them." } },
            { "msg.align.needthree", new[] {
                "分布至少需要选中 3 个对象。\n（打开“对齐到对象”后，也可以让其他对象在第一个选中的对象范围内等距排开。）",
                "Distributing needs at least 3 selected objects.\n(With Align to Object on, you can also spread the other objects evenly inside the first object you select.)" } },
            { "msg.align.unmoved", new[] {
                "有 {0} 个对象无法移动（可能被锁定了），其他对象已经对齐。",
                "{0} of the objects could not be moved (they may be locked). The others were aligned." } },
            { "msg.align.failed", new[] { "对齐失败：\n{0}", "Could not align:\n{0}" } },
            { "title.rotate", new[] { "旋转", "Rotate" } },
            { "title.merge", new[] { "布尔运算", "Merge Shapes" } },
            { "title.order", new[] { "层次", "Order" } },
            { "msg.order.child", new[] {
                "无法调整这个组合内对象的层次。\n可以先取消组合（Ctrl+Shift+G），调整后再重新组合。",
                "The order of this object inside its group could not be changed.\nUngroup first (Ctrl+Shift+G), change the order, then group again." } },
            { "msg.shape.nowindow", new[] {
                "请先打开一个演示文稿，并在普通编辑视图中选中对象。",
                "Open a presentation and select objects in the normal editing view." } },
            { "msg.shape.noselection", new[] {
                "请先在幻灯片上选中对象。\n可以按住 Shift / Ctrl 逐个点选，或用鼠标拖出选框一次选中多个。",
                "Select objects on the slide first.\nShift- or Ctrl-click to pick several, or drag a selection box around them." } },
            { "msg.shape.failed", new[] { "操作失败：\n{0}", "That did not work:\n{0}" } },
            { "msg.merge.needtwo", new[] {
                "布尔运算至少需要选中 2 个形状。\n先单击要保留格式的形状，再按住 Shift 或 Ctrl 单击其他形状。",
                "Merging needs at least 2 selected shapes.\nClick the shape whose format you want to keep first, then Shift- or Ctrl-click the others." } },
            { "msg.merge.grouped", new[] {
                "组合不能直接做布尔运算。请先取消组合（Ctrl+Shift+G），再选中要运算的形状。",
                "Groups cannot be merged. Ungroup them first (Ctrl+Shift+G), then select the shapes to merge." } },
            { "msg.merge.failed", new[] {
                "无法对这些对象做布尔运算：\n{0}\n\n表格、图表、SmartArt 等对象不能参与布尔运算。",
                "These objects cannot be merged:\n{0}\n\nTables, charts, SmartArt and similar objects cannot take part in merging." } },

            { "title.style", new[] { "样式", "Style" } },
            { "msg.style.none", new[] {
                "选中的对象里没有可以这样设置的形状。\n（线条没有填充；表格、图表等对象请用 PowerPoint 自带的格式工具。）",
                "None of the selected objects can take this setting.\n(Lines have no fill; for tables, charts and similar objects use PowerPoint's own format tools.)" } },
            { "msg.cap.needsslide", new[] {
                "线端类型只能设置给普通幻灯片上的对象。\n（母版、版式、备注页里的对象，请用“设置形状格式 → 线条 → 线端类型”。）",
                "The cap type can only be set for objects on a slide.\n(For objects on a master, a layout or a notes page use Format Shape > Line > Cap type.)" } },
            { "err.cap.copy", new[] {
                "读不了演示文稿的临时副本（设置了打开密码的演示文稿不支持这一项）。",
                "The temporary copy of the presentation could not be read (presentations with a password to open are not supported here)." } },

            // ---- matrix layout and cut
            { "matrix.layout.title", new[] { "矩阵布局", "Matrix layout" } },
            { "matrix.cut.title", new[] { "矩阵裁剪", "Matrix cut" } },
            { "matrix.selected", new[] { "已选中 {0} 个对象，改数值时幻灯片上会跟着变。", "{0} objects selected. The slide follows as you change the values." } },
            { "matrix.cut.sub", new[] { "把选中的图片或形状切成小块，每块都是独立的对象。", "Cuts the selected picture or shape into pieces, each an object of its own." } },
            { "matrix.columns", new[] { "横向个数（列）", "Across (columns)" } },
            { "matrix.rows", new[] { "纵向个数（行）", "Down (rows)" } },
            { "matrix.gapx", new[] { "横向间距（厘米）", "Horizontal gap (cm)" } },
            { "matrix.gapy", new[] { "纵向间距（厘米）", "Vertical gap (cm)" } },
            { "matrix.byposition", new[] { "按现在的位置排（从上到下、从左到右）", "Fill by where they are now (top to bottom, left to right)" } },
            { "matrix.hint.layout", new[] { "{0} 个对象排成 {1} 列 × {2} 行。", "{0} objects in {1} columns × {2} rows." } },
            { "matrix.hint.cut", new[] { "切成 {0} 列 × {1} 行，共 {2} 块。", "{0} columns × {1} rows: {2} pieces." } },
            { "matrix.hint.one", new[] { "1 × 1 不需要切。", "1 × 1 leaves nothing to cut." } },
            { "matrix.hint.count", new[] { "个数请输入 1 到 {0} 之间的整数。", "Enter whole numbers from 1 to {0}." } },
            { "matrix.hint.gap", new[] { "间距请输入 -10 到 50 之间的数值（厘米）。", "Enter gaps from -10 to 50 (centimetres)." } },
            { "matrix.note.text", new[] { "形状上的文字切不开，会被去掉。", "Text on the shape cannot be cut and is left out." } },
            { "msg.matrix.needtwo", new[] {
                "矩阵布局至少需要选中 2 个对象。\n可以按住 Shift / Ctrl 逐个点选，或用鼠标拖出选框一次选中多个。",
                "Matrix layout needs at least 2 selected objects.\nShift- or Ctrl-click to pick several, or drag a selection box around them." } },
            { "msg.matrix.cut.unsupported", new[] {
                "矩阵裁剪一次只能切一张图片或一个封闭形状。\n（线条、组合、表格、图表，以及组合里面的对象不支持。）",
                "Matrix cut takes one picture or one closed shape at a time.\n(Lines, groups, tables, charts and objects inside a group are not supported.)" } },
            { "msg.matrix.cut.none", new[] { "没有切出任何小块，原对象保持不变。", "No pieces came out; the object is left as it is." } },

            // ---- slide size
            { "size.title", new[] { "幻灯片尺寸", "Slide size" } },
            { "size.current", new[] { "当前：{0} × {1} 厘米", "Now: {0} × {1} cm" } },
            { "size.width", new[] { "宽度（厘米）", "Width (cm)" } },
            { "size.height", new[] { "高度（厘米）", "Height (cm)" } },
            { "size.swap", new[] { "交换", "Swap" } },
            { "size.presets", new[] { "常用尺寸", "Common sizes" } },
            { "size.preset.wide", new[] { "宽屏 16:9", "Widescreen 16:9" } },
            { "size.preset.standard", new[] { "标准 4:3", "Standard 4:3" } },
            { "size.preset.a4", new[] { "A4 横向", "A4 landscape" } },
            { "size.lock", new[] { "锁定宽高比（改一个，另一个跟着变）", "Lock the proportions (change one, the other follows)" } },
            { "size.hint.scale", new[] { "已有内容会等比缩放到 {0}%，并保持居中。", "What is on the slides is scaled to {0}% and stays centred." } },
            { "size.hint.same", new[] { "已有内容大小不变，保持居中。", "What is on the slides keeps its size and stays centred." } },
            { "size.hint.nochange", new[] { "尺寸没有变化。", "The size is unchanged." } },
            { "size.hint.invalid", new[] { "请输入 2.54 到 142.24 之间的数值（厘米）。", "Enter values from 2.54 to 142.24 (centimetres)." } },
            { "size.note", new[] { "线条粗细和阴影等效果保持不变，和 PowerPoint 的“确保适合”一样。", "Line weights and effects keep their size, as with PowerPoint's Ensure Fit." } },
            { "msg.size.failed", new[] { "设置尺寸失败：\n{0}", "The slide size could not be changed:\n{0}" } },

            // ---- slim down
            { "slim.title", new[] { "PPT 瘦身", "Slim down presentation" } },
            { "slim.overview", new[] { "当前大小：{0}", "Size now: {0}" } },
            { "slim.part.images", new[] { "图片 {0} 张，{1}", "{0} pictures, {1}" } },
            { "slim.part.media", new[] { "音视频 {0}", "Video and audio {0}" } },
            { "slim.part.other", new[] { "其他 {0}", "Everything else {0}" } },
            { "slim.none", new[] { "无", "none" } },
            { "slim.ppi.caption", new[] { "图片分辨率上限（按图片在幻灯片上显示的大小计算）", "Resolution limit (for the size a picture has on its slide)" } },
            { "slim.ppi.keep", new[] { "不缩小", "Keep" } },
            { "slim.ppi.hint.0", new[] { "不减少像素，只重新压缩。", "Keeps every pixel and only compresses again." } },
            { "slim.ppi.hint.330", new[] { "高清：放大看、高分辨率打印都清晰。", "High definition: sharp when zoomed in or printed at high resolution." } },
            { "slim.ppi.hint.220", new[] { "推荐：打印和 4K 屏幕全屏放映都清晰。", "Recommended: sharp in print and full-screen on a 4K display." } },
            { "slim.ppi.hint.150", new[] { "投影仪和普通屏幕放映足够，文件更小。", "Enough for projectors and ordinary screens; smaller files." } },
            { "slim.ppi.hint.96", new[] { "最小，适合发邮件；放大看会模糊。", "Smallest, good for e-mail; blurry when zoomed in." } },
            { "slim.quality.caption", new[] { "图片质量（JPEG）：85 以上几乎看不出差别，60 以下会出现色块", "Picture quality (JPEG): hard to tell apart above 85, blocky below 60" } },
            { "slim.tojpeg", new[] { "把不带透明的照片从 PNG 转成 JPG（截图和图表仍保持 PNG）", "Save photos without transparency as JPG instead of PNG (charts stay PNG)" } },
            { "slim.idle", new[] {
                "点“开始压缩”看看能省多少，满意了再“另存为…”。原文件不会被改动。",
                "Click Compress to see how much it saves, then Save As… when you like the result. The original file is not changed." } },
            { "slim.changed", new[] { "设置改了，再点一次“开始压缩”看新的结果。", "The settings have changed: click Compress again for the new result." } },
            { "slim.preparing", new[] { "正在分析…", "Analysing…" } },
            { "slim.working", new[] { "正在处理图片 {0} / {1}…", "Compressing picture {0} of {1}…" } },
            { "slim.result.detail", new[] { "改动了 {0} 张图片，{1} 张保持原样。", "{0} pictures changed, {1} left as they are." } },
            { "slim.result.none", new[] { "按当前设置，这份演示文稿已经没什么可压的了。", "With these settings there is next to nothing to gain in this presentation." } },
            { "slim.start", new[] { "开始压缩", "Compress" } },
            { "slim.cancel", new[] { "取消", "Cancel" } },
            { "slim.saveas", new[] { "另存为…", "Save As…" } },
            { "slim.saved", new[] { "已保存：{0}", "Saved: {0}" } },
            { "slim.dlg", new[] { "另存瘦身后的演示文稿", "Save the slimmed presentation" } },
            { "filter.pptx", new[] { "PowerPoint 演示文稿 (*.pptx)|*.pptx", "PowerPoint presentation (*.pptx)|*.pptx" } },
            { "filter.pptm", new[] { "启用宏的 PowerPoint 演示文稿 (*.pptm)|*.pptm", "PowerPoint macro-enabled presentation (*.pptm)|*.pptm" } },
            { "slim.suffix", new[] { "_压缩", "_compressed" } },
            { "msg.slim.nowindow", new[] { "请先打开一个演示文稿。\n（受保护的视图下无法使用。）", "Open a presentation first.\n(Not available in Protected View.)" } },
            { "msg.slim.samefile", new[] { "不能覆盖正在打开的这份演示文稿，请换一个文件名。", "The presentation that is open cannot be overwritten. Choose another file name." } },
            { "msg.slim.failed", new[] { "瘦身失败：\n{0}", "Slimming failed:\n{0}" } },
            { "msg.slim.locked", new[] {
                "\n\n如果目标文件正在 PowerPoint 或其他程序里打开，请先关闭它。",
                "\n\nIf the target file is open in PowerPoint or another program, close it first." } },

            // ---- weight dialog
            { "weight.title", new[] { "线条粗细", "Line weight" } },
            { "weight.caption", new[] { "粗细（磅）", "Weight (points)" } },
            { "weight.hint", new[] { "请输入 0.05 到 100 之间的数值，例如 1.25", "Enter a value from 0.05 to 100, for example 1.25" } },

            // ---- colour picker
            { "picker.fill", new[] { "填充颜色", "Fill color" } },
            { "picker.outline", new[] { "轮廓颜色", "Outline color" } },
            { "picker.text", new[] { "文字颜色", "Text color" } },
            { "picker.eyedropper", new[] { "从屏幕上取色", "Pick a color from the screen" } },
            { "picker.title", new[] { "背景颜色", "Background color" } },
            { "picker.new", new[] { "新颜色", "New" } },
            { "picker.current", new[] { "当前", "Current" } },
            { "picker.hex", new[] { "十六进制", "Hex" } },
            { "picker.palette", new[] { "常用颜色", "Colors" } },
            { "picker.recent", new[] { "最近使用", "Recent" } },
            { "picker.recent.empty", new[] { "用过的颜色会出现在这里", "Colors you choose will appear here" } },
            { "picker.ok", new[] { "确定", "OK" } },
            { "picker.cancel", new[] { "取消", "Cancel" } },
            { "picker.close", new[] { "关闭", "Close" } },
            { "about.title", new[] { "关于", "About" } },
            { "about.version", new[] { "版本 {0}", "Version {0}" } },
            { "about.desc", new[] { "为 SCI 论文配图和科研绘图准备的 PowerPoint 插件，免费、开源。", "A free, open-source PowerPoint add-in for figures in SCI papers and other scientific drawings." } },
            { "about.author", new[] { "作者", "Author" } },
            { "about.home", new[] { "主页", "Home page" } },
            { "about.license", new[] { "许可证", "Licence" } },
            { "about.license.text", new[] { "MIT License", "MIT License" } },
            { "about.update", new[] { "更新", "Updates" } },
            { "about.close", new[] { "关闭", "Close" } },
            { "update.check", new[] { "检查更新", "Check for Updates" } },
            { "update.install", new[] { "下载并安装 {0}", "Download and Install {0}" } },
            { "update.downloading.button", new[] { "正在下载…", "Downloading…" } },
            { "update.installnow", new[] { "立即安装", "Install Now" } },
            { "update.prompt.title", new[] { "安装 {0}", "Install {0}" } },
            { "update.prompt.text", new[] {
                "新版本已下载并核对无误。安装前要先关闭 PowerPoint：\n\n• 已经保存过的演示文稿会自动保存；\n• 新建、还没保存过的，PowerPoint 会问你要不要保存。\n\nPowerPoint 关闭后马上安装，设置会保留。",
                "The new version is downloaded and checked. PowerPoint has to close for it to be installed:\n\n• presentations saved before are saved now;\n• for new ones never saved, PowerPoint asks you.\n\nIt is installed as soon as PowerPoint has closed. Your settings are kept." } },
            { "update.prompt.later", new[] { "稍后", "Later" } },
            { "update.prompt.close", new[] { "保存并关闭 PowerPoint", "Save and Close PowerPoint" } },
            { "update.retry", new[] { "重试", "Try Again" } },
            { "update.notes", new[] { "看看新版本改了什么", "What's new in it" } },
            { "update.idle", new[] { "当前是 {0}。点“检查更新”看看 GitHub 上有没有新版本。", "This is version {0}. Click Check for Updates to see whether GitHub has a newer one." } },
            { "update.checking", new[] { "正在向 GitHub 查询最新版本…", "Asking GitHub for the newest version…" } },
            { "update.latest", new[] { "已经是最新版本（{0}）。", "You have the newest version ({0})." } },
            { "update.available", new[] { "有新版本 {0}（当前 {1}）。", "Version {0} is out (you have {1})." } },
            { "update.downloading.start", new[] { "正在下载 {0}…", "Downloading {0}…" } },
            { "update.downloading", new[] { "正在下载 {0}… {1}%", "Downloading {0}… {1}%" } },
            { "update.ready", new[] {
                "{0} 已下载并核对无误。点“立即安装”会保存并关闭 PowerPoint，然后安装。",
                "Version {0} is downloaded and checked. Install Now saves and closes PowerPoint, then installs it." } },
            { "update.err.net", new[] { "连不上 GitHub（{0}）。检查网络后重试，或者打开上面的主页手动下载。", "Could not reach GitHub ({0}). Check the connection and try again, or download it from the home page above." } },
            { "update.err.bad", new[] { "下载的文件不完整，或者和 GitHub 公布的不一致，已经删除。请重试。", "The file downloaded was incomplete or not the one GitHub lists, and has been deleted. Try again." } },
            { "update.err.answer", new[] { "GitHub 的回答里找不到安装包。可以打开上面的主页手动下载。", "GitHub's answer has no installer in it. You can download it from the home page above." } },
            { "update.err.start", new[] { "安装包已下载到 {0}，但没能打开（{1}）。可以关闭 PowerPoint 后双击运行它。", "The installer was downloaded to {0} but could not be started ({1}). Close PowerPoint and run it yourself." } },
            { "update.err.other", new[] { "检查更新失败：{0}", "Updating failed: {0}" } },


            // ---- errors raised by the export code
            { "err.svg", new[] { "PowerPoint 导出的 SVG 内容无法识别。", "The SVG written by PowerPoint could not be understood." } },
            { "err.bounds", new[] { "无法确定选中内容的范围。", "Could not determine the bounds of the selection." } },
            { "err.notfound", new[] { "在临时副本中找不到选中的对象，请重新选择后再试。", "The selected objects could not be found in the temporary copy. Select them again and retry." } },
            { "err.pdf", new[] { "PDF 结构无法识别（{0}）。", "The PDF written by PowerPoint has an unexpected structure ({0})." } },
            { "err.outside", new[] { "选中的内容不在幻灯片范围内，无法导出。", "The selection lies outside the slide and cannot be exported." } },
            { "err.toolarge", new[] {
                "图片太大（{0} × {1} 像素）。请在“图片分辨率”里选一个更小的数值，或者少选一些内容。",
                "The picture would be too large ({0} × {1} pixels). Choose a lower image resolution or select less." } },
            { "err.image", new[] { "PowerPoint 没有生成图片，请重新选择后再试。", "PowerPoint did not produce a picture. Select the objects again and retry." } },
        };
    }
}
