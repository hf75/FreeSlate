using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Office 2016 charts (cx:chartSpace, catalog: chart.ex) drawn natively where a file has no fallback picture of them:
/// the chart is drawn as a classic chart frame (title, legend, axes, gridlines, display units) built from it,
/// histograms and Pareto charts with their bars and line, and the plot of waterfalls, funnels, box and whisker charts,
/// treemaps and sunbursts laid out here on top of the frame.
/// </summary>
public sealed partial class ChartRenderer
{
    ChartExModel? ex;

    /// <summary>The chartex plot drawn over the frame's gridlines with the frame's axes, or over its whole plot area.</summary>
    Func<List<AxisLayout>, Box, string>? exAxisPlot;
    Func<Box, string>? exPlot;

    // ---------------------------------------------------------------- layout

    // Office 2016 charts are laid out tighter than classic ones (measured with PowerPoint on charts from 130 to 450 pt
    // wide in 11.97 pt Aptos, s the font size, L the line height): the title's line 5.15 pt from the top, the plot area
    // 6 pt from the sides and the bottom, 4.25 pt below the title's line, 9.2 pt below the legend's last line; axis
    // labels 6.9 pt from the plot area, value labels reaching 1.5 pt and category labels 1 pt into the margin.
    const double ExTitleTop = 5.15, ExMargin = 6, ExTitleGap = 4.25, ExLegendGap = 8.3, ExLegendPlotGap = 9.2, ExLabelGap = 6.9,
        ExValueBleed = 1.5, ExCategoryBleed = 1;

    // Legends: rows a line plus 4.14 pt apart, square keys 0.5 s wide 0.375 s before their text, entries 0.66 s apart,
    // at most 80 % of the chart wide before they wrap into columns.
    const double ExLegendRowExtra = 4.14, ExKey = 0.5, ExKeyGap = 0.375, ExEntryGap = 0.66, ExLegendShare = 0.8;

    // Word lays these legends out by measures of its own (measured with docx/local/wfl-*: waterfall legends of 7 to 16
    // pt at the top, the bottom and the right of a 432 x 252 pt chart): keys 7.2 pt whatever the text's size, 3.9 pt
    // before their text, entries 7.4 pt apart, rows at least 14.08 pt high and 3.92 pt apart, key and line centered in
    // them; a row at the top 9.2 pt below the title's line or 10.96 pt inside the chart and 1.62 pt right of its
    // middle, one at the bottom 10.96 pt inside, one at the side 10.96 pt inside and centered between those; the plot
    // area 9.16 pt below one at the top (14.65 pt to its top gridline over 9 pt labels), 10.27 pt above one at the
    // bottom and 13.68 pt from one at the side.
    const double WordExKey = 7.2, WordExKeyGap = 3.9, WordExEntryGap = 7.4, WordExRow = 14.08, WordExRowGap = 3.92,
        WordExLegendGap = 9.2, WordExMargin = 10.96, WordExLegendShift = 1.62, WordExPlotGap = 9.16, WordExPlotGapBelow = 10.27,
        WordExPlotGapSide = 13.68;

    /// <summary>How category labels along the bottom fit: in a row, staggered in two rows, or turned (degrees).</summary>
    enum ExLabelMode { Straight, Staggered, Rotated }

    /// <summary>
    /// The way category labels of the given widest width fit their slots (measured on labels 1 to 2.3 slots wide: in a
    /// row while they fit, staggered up to 1.3 slots, turned by −30° up to 1.58 slots, by −60° up to 2.15 slots, else
    /// upright at −90°).
    /// </summary>
    static (ExLabelMode Mode, double Rotation) ExLabels(double widest, double slot) => (widest / Math.Max(1e-9, slot)) switch
    {
        <= 1 => (ExLabelMode.Straight, 0),
        <= 1.3 => (ExLabelMode.Staggered, 0),
        <= 1.58 => (ExLabelMode.Rotated, -30),
        <= 2.15 => (ExLabelMode.Rotated, -60),
        _ => (ExLabelMode.Rotated, -90),
    };

    /// <summary>Truncates a category label with "..." to at most <paramref name="maxWidth"/>.</summary>
    static string ExTruncate(string label, TextStyle style, double maxWidth)
    {
        if (Width(label, style) <= maxWidth)
            return label;
        const string ellipsis = "...";
        var ellipsisWidth = Width(ellipsis, style);
        if (maxWidth <= ellipsisWidth)
            return ellipsis;
        var lo = 0;
        var hi = label.Length;
        while (lo < hi)
        {
            var mid = (lo + hi + 1) / 2;
            if (Width(label[..mid].TrimEnd() + ellipsis, style) <= maxWidth)
                lo = mid;
            else
                hi = mid - 1;
        }
        return lo > 0 ? label[..lo].TrimEnd() + ellipsis : ellipsis;
    }

    /// <summary>The extent of category labels below the axis: a line, two staggered lines, or the turned label's height.</summary>
    static double ExLabelExtent(AxisLayout layout, ExLabelMode mode)
    {
        var lineHeight = LineHeight(layout.Style);
        var a = Math.Abs(layout.Rotation) * Math.PI / 180;
        return mode switch
        {
            ExLabelMode.Straight => lineHeight,
            ExLabelMode.Staggered => 2 * lineHeight,
            _ => layout.MaxLabelWidth * Math.Sin(a) + lineHeight * Math.Cos(a),
        };
    }

    /// <summary>
    /// The plot area of an Office 2016 chart with its axis labels (see <see cref="ExMargin"/>): below the title or the
    /// legend, the chart's margin elsewhere.
    /// </summary>
    Box ExOuterPlot(TitleLayout? title, LegendLayout? legend)
    {
        if (Excel)
            return ExcelOuterPlot(title, legend);
        double top = ExMargin, bottom = height - ExMargin, left = ExMargin, right = width - ExMargin;
        // Pareto charts, with their percentages on a second axis, keep 7.5 pt more on both sides (measured).
        if (ex?.VisibleSeries.Any(s => s.Layout == "paretoLine") == true)
            (left, right) = (left + 7.5, right - 7.5);
        if (title is { Overlay: false })
        {
            switch ((string?)ex?.Title?.Attribute("pos") ?? "t")
            {
                case "b": bottom = title.Box.Y + TitlePaddingY - ExTitleGap; break;
                case "l": left = title.Box.Right - TitlePaddingX + ExTitleGap; break;
                case "r": right = title.Box.X + TitlePaddingX - ExTitleGap; break;
                default: top = title.Bottom - TitlePaddingY + ExTitleGap; break;
            }
        }
        if (legend is { Overlay: false })
        {
            var word = slide.Presentation.Word;
            switch (legend.Position)
            {
                case "t": top = word ? legend.Box.Bottom + WordExPlotGap : legend.Box.Bottom - ExLegendRowExtra / 2 + ExLegendPlotGap; break;
                case "b": bottom = word ? legend.Box.Y - WordExPlotGapBelow : legend.Box.Y + ExLegendRowExtra / 2 - ExLegendPlotGap; break;
                case "l": left = legend.Box.Right + (word ? WordExPlotGapSide : ExLegendPlotGap); break;
                default: right = legend.Box.X - (word ? WordExPlotGapSide : ExLegendPlotGap); break;
            }
        }
        return new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    /// <summary>
    /// The inner plot area of an Office 2016 chart: value labels beside it (and half a line above it, 1.43 pt less
    /// below a title alone), display unit labels where shown, category labels on the left (funnels) or along the
    /// bottom in the way they fit (truncated with "..." on very short charts where full rotated labels would crush the
    /// plot), the first turned label kept 4.8 pt from the chart's left edge and the last staggered one 5.5 pt from its
    /// right edge (measured).
    /// </summary>
    Box ExInnerPlot(Box outer, List<AxisLayout> axes, bool legendAbove)
    {
        double left = outer.X, top = outer.Y, right = outer.Right, bottom = outer.Bottom;
        foreach (var layout in axes.Where(a => a.HasLabels && !a.Axis.Horizontal))
        {
            var extent = layout.MaxLabelWidth + ExLabelGap - ExValueBleed;
            if (UnitLabel(layout.Axis) is { } unit)
                extent += LineHeight(unit.Style) + UnitLabelColumn;
            if (layout.Axis.Position == "r")
                right = Math.Min(right, outer.Right - extent);
            else
                left = Math.Max(left, outer.X + extent);
            if (layout.Axis.IsValue)
                top = Math.Max(top, outer.Y + LineHeight(layout.Style) / 2 - (legendAbove || slide.Presentation.Word ? 0 : 1.43));
        }
        foreach (var layout in axes.Where(a => a.HasLabels && a.Axis.Horizontal && !a.Axis.IsValue))
        {
            var baseLeft = left;
            var baseRight = right;
            var sourceLabels = layout.Names.Count > 0 ? layout.Names : layout.Labels;
            var fullMaxWidth = sourceLabels.Count == 0 ? 0 : sourceLabels.Max(l => Width(l, layout.Style));
            var lineHeight = LineHeight(layout.Style);
            var n = Math.Max(1, layout.Categories);
            var mode = ExLabelMode.Straight;
            var activeLabels = sourceLabels;
            var activeMaxWidth = fullMaxWidth;

            for (var pass = 0; pass < 3; pass++)
            {
                var slot = (right - left) / n;
                (mode, layout.Rotation) = ExLabels(activeMaxWidth, slot);
                if (mode == ExLabelMode.Rotated && layout.Rotation > -90)
                {
                    // The first label's upper left corner stays 4.8 pt inside the chart: cx1 − w cos a − L/2 sin a ≥ 4.8.
                    var a = -layout.Rotation * Math.PI / 180;
                    var reach = Width(activeLabels.FirstOrDefault() ?? "", layout.Style) * Math.Cos(a) + lineHeight / 2 * Math.Sin(a);
                    left = Math.Max(left, (4.8 + reach - right / (2 * n)) / (1 - 1.0 / (2 * n)));
                }
                else if (mode == ExLabelMode.Staggered)
                {
                    // The last label, centered on its category, ends 5.5 pt before the chart's right edge.
                    var last = Width(activeLabels.LastOrDefault() ?? "", layout.Style);
                    right = Math.Min(right, (width - 5.5 - last / 2 - left / (2 * n)) / (1 - 1.0 / (2 * n)));
                }
            }

            // In very short charts (or where a long rotated label would eat over a third of the chart height),
            // PowerPoint caps the label band height and truncates long labels with "..." (measured with chartex-p2 #7
            // and chartex-p4 #7: "Lange Kategorie 1" -> "Lange...").
            var maxLabelHeight = Math.Max(2 * lineHeight, (outer.Bottom - top) * 0.36);
            var extent = ExLabelExtent(new AxisLayout { Axis = layout.Axis, Style = layout.Style, Groups = layout.Groups, MaxLabelWidth = activeMaxWidth, Rotation = layout.Rotation }, mode);
            if (mode == ExLabelMode.Rotated && extent > maxLabelHeight + 0.5)
            {
                left = baseLeft;
                right = baseRight;
                var slot = (right - left) / n;
                // Prefer 2-row staggered horizontal with ellipsis when 2 lines fit cleanly inside the budget and each
                // truncated label stays legible; otherwise keep the rotated angle truncated to maxLabelHeight.
                var staggerWidth = Math.Min(slot * 1.28, Math.Max(slot * 0.95, 36));
                if (2 * lineHeight <= maxLabelHeight && staggerWidth >= Width("A...", layout.Style))
                {
                    mode = ExLabelMode.Staggered;
                    layout.Rotation = 0;
                    activeLabels = sourceLabels.Select(l => ExTruncate(l, layout.Style, staggerWidth)).ToList();
                    activeMaxWidth = activeLabels.Count == 0 ? 0 : activeLabels.Max(l => Width(l, layout.Style));
                    var last = Width(activeLabels.LastOrDefault() ?? "", layout.Style);
                    right = Math.Min(right, (width - 5.5 - last / 2 - left / (2 * n)) / (1 - 1.0 / (2 * n)));
                }
                else
                {
                    var a = Math.Abs(layout.Rotation) * Math.PI / 180;
                    var maxW = Math.Max(Width("...", layout.Style), (maxLabelHeight - lineHeight * Math.Cos(a)) / Math.Max(0.25, Math.Sin(a)));
                    activeLabels = sourceLabels.Select(l => ExTruncate(l, layout.Style, maxW)).ToList();
                    activeMaxWidth = activeLabels.Count == 0 ? 0 : activeLabels.Max(l => Width(l, layout.Style));
                    if (layout.Rotation > -90)
                    {
                        var reach = Width(activeLabels.FirstOrDefault() ?? "", layout.Style) * Math.Cos(a) + lineHeight / 2 * Math.Sin(a);
                        left = Math.Max(left, (4.8 + reach - right / (2 * n)) / (1 - 1.0 / (2 * n)));
                    }
                }
            }
            else if (mode == ExLabelMode.Rotated && layout.Rotation == -30 && left - baseLeft > (baseRight - baseLeft) * 0.14)
            {
                // Long labels at -30° that would push the plot right by >14% of its width truncate with "..." instead
                // (measured with chartex-p2 #7 middle chart: 4 slots, "Lange Kategorie 1" -> "Lange...").
                left = baseLeft;
                var slot = (right - left) / n;
                var a = 30.0 * Math.PI / 180;
                var availReach = Math.Max(16, (left + slot / 2) - 4.8 - lineHeight / 2 * Math.Sin(a));
                var maxW = Math.Max(Width("...", layout.Style), availReach / Math.Cos(a));
                activeLabels = sourceLabels.Select(l => ExTruncate(l, layout.Style, maxW)).ToList();
                activeMaxWidth = activeLabels.Count == 0 ? 0 : activeLabels.Max(l => Width(l, layout.Style));
                var reach = Width(activeLabels.FirstOrDefault() ?? "", layout.Style) * Math.Cos(a) + lineHeight / 2 * Math.Sin(a);
                left = Math.Max(left, (4.8 + reach - right / (2 * n)) / (1 - 1.0 / (2 * n)));
            }

            layout.Labels = activeLabels;
            layout.MaxLabelWidth = activeMaxWidth;
            layout.ExMode = mode;
            bottom = Math.Min(bottom, outer.Bottom + ExCategoryBleed - ExLabelExtent(layout, mode) - ExLabelGap);
        }
        return new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    /// <summary>A label's style on a fill: white text on dark fills, its own on light ones.</summary>
    static TextStyle Contrasting(TextStyle style, Fill fill) =>
        Fill.MainColor(fill) is { } color && 0.299 * color.R + 0.587 * color.G + 0.114 * color.B < 0.5 ? style with { Color = RgbColor.White } : style;

    /// <summary>The baseline of a label whose capitals are centered on <paramref name="center"/> (measured on value labels).</summary>
    static double ExCenteredBaseline(TextStyle style, double center) => center + 0.3285 * style.Size;

    /// <summary>
    /// Axis labels of an Office 2016 chart: value labels and category labels on the left right-aligned 6.9 pt from the
    /// plot area with their capitals centered on their tick or category; display unit labels beside vertical value
    /// axes; category labels below it centered on their category (staggered ones alternating, the first in the lower
    /// row), turned ones ending at their category with the middle of their line, their highest corner 6.9 pt below the
    /// plot area.
    /// </summary>
    string ExAxisLabels(AxisLayout layout, Box plot)
    {
        if (Excel)
            return ExcelAxisLabels(layout, plot);
        var svg = new StringBuilder();
        var style = layout.Style;
        var lineHeight = LineHeight(style);
        var positions = layout.Axis.IsValue
            ? layout.Scale.Ticks().Select(layout.Map).ToList()
            : Enumerable.Range(0, layout.Categories).Select(layout.Center).ToList();
        for (var i = 0; i < layout.Labels.Count && i < positions.Count; i++)
        {
            var label = layout.Labels[i];
            var itemStyle = i < layout.LabelColors.Count && layout.LabelColors[i] is { } numColor ? style with { Color = numColor } : style;
            var w = Width(label, itemStyle);
            var p = positions[i];
            if (!layout.Axis.Horizontal)
            {
                var x = layout.Axis.Position == "r" ? plot.Right + ExLabelGap : plot.X - ExLabelGap - w;
                svg.Append(text.Label(label, itemStyle, x, ExCenteredBaseline(itemStyle, p)));
                continue;
            }
            var top = plot.Bottom + ExLabelGap;
            switch (layout.ExMode)
            {
                case ExLabelMode.Rotated:
                {
                    var anchorY = top + lineHeight / 2 * Math.Cos(-layout.Rotation * Math.PI / 180);
                    svg.Append($"<g transform=\"translate({Px(p)} {Px(anchorY)}) rotate({Units.Css(layout.Rotation)})\">");
                    svg.Append(text.Label(label, itemStyle, -w, (Ascent(itemStyle) - Descent(itemStyle)) / 2));
                    svg.Append("</g>");
                    break;
                }
                case ExLabelMode.Staggered:
                    svg.Append(text.Label(label, itemStyle, p - w / 2, top + (i % 2 == 0 ? lineHeight : 0) + Ascent(itemStyle)));
                    break;
                default:
                    svg.Append(text.Label(label, itemStyle, p - w / 2, top + Ascent(itemStyle)));
                    break;
            }
        }
        if (!layout.Axis.Horizontal && layout.Axis.IsValue)
            svg.Append(ExUnitLabel(layout, layout.Axis.Position == "r" ? plot.Right : plot.X));
        return svg.ToString();
    }

    /// <summary>
    /// The legend of an Office 2016 chart (see <see cref="ExLegendRowExtra"/>): its entries packed in a row centered
    /// (or aligned per cx:legend/@align) below the title, in columns as wide as the widest entry where the row would
    /// be too wide, or stacked beside the plot area.
    /// </summary>
    LegendLayout ExLegend(XElement element, TextStyle style, List<LegendEntry> entries, TitleLayout? title)
    {
        var s = style.Size;
        var lineHeight = LineHeight(style);
        var word = slide.Presentation.Word;
        // A row's height and the rows' pitch; Word's rows stand apart, PowerPoint's run on.
        var row = word ? Math.Max(lineHeight, WordExRow) : lineHeight + ExLegendRowExtra;
        var pitch = word ? row + WordExRowGap : row;
        var gap = Excel ? ExcelEntryGap : word ? WordExEntryGap : ExEntryGap * s;
        var widths = entries.Select(e => Excel ? ExcelEntry + ExcelTextRest * Width(e.Text, style) : (word ? WordExKey + WordExKeyGap : (ExKey + ExKeyGap) * s) + Width(e.Text, style)).ToList();
        var most = Excel ? width * ExcelLegendShare - ExcelLegendRest : width * ExLegendShare;
        var position = ChartModel.Val(element, "legendPos") ?? "r";
        var align = (string?)ex?.Legend?.Attribute("align") ?? "ctr";
        var layout = new LegendLayout
        {
            Position = position,
            Style = style,
            Entries = entries,
            Box = new Box(0, 0, 0, 0),
            Overlay = model.Says(element, "overlay"),
            SpPr = element.Element(Ns.C + "spPr"),
            Ex = true,
        };
        var titleOnTop = title is { Overlay: false } && ((string?)ex?.Title?.Attribute("pos") ?? "t") == "t";
        var titleLine = titleOnTop ? title!.Bottom - TitlePaddingY + (word ? WordExLegendGap : ExLegendGap) : word ? WordExMargin : ExMargin;
        var margin = word ? WordExMargin : ExMargin;
        Box box;
        if (position is "t" or "b")
        {
            var rowWidth = widths.Sum() + gap * (entries.Count - 1);
            var columns = entries.Count;
            var columnWidth = 0.0;
            if (rowWidth > most && entries.Count > 1)
            {
                columnWidth = widths.Max() + gap;
                var fit = Math.Max(1, (int)Math.Floor((most + gap) / columnWidth));
                var rowCount = (int)Math.Ceiling(entries.Count / (double)fit);
                columns = (int)Math.Ceiling(entries.Count / (double)rowCount);
                rowWidth = columns * columnWidth - gap;
            }
            var rows = (int)Math.Ceiling(entries.Count / (double)columns);
            for (var i = 0; i < entries.Count; i++)
            {
                var (at, col) = Math.DivRem(i, columns);
                var x = columnWidth > 0 ? col * columnWidth : Enumerable.Range(at * columns, col).Sum(j => widths[j] + gap);
                layout.Placed.Add((entries[i], x, word ? pitch * at + row / 2 : pitch * (at + 0.5)));
            }
            var h = word ? rows * pitch - pitch + row : rows * pitch;
            var y = position == "b" ? height - margin - h : word ? titleLine : titleLine - ExLegendRowExtra / 2;
            var lx = align switch
            {
                "min" => margin,
                "max" => width - margin - rowWidth,
                _ => (width - rowWidth) / 2 + (Excel ? ExcelLegendShift : word ? WordExLegendShift : 0),
            };
            box = new Box(lx, y, rowWidth, h);
        }
        else
        {
            var w = widths.Max();
            var h = word ? pitch * entries.Count - pitch + row : pitch * entries.Count;
            for (var i = 0; i < entries.Count; i++)
                layout.Placed.Add((entries[i], 0, word ? pitch * i + row / 2 : pitch * (i + 0.5)));
            var areaTop = word ? titleLine : titleLine - ExLegendRowExtra / 2;
            var x = position == "l" ? margin + (Excel ? ExcelLeftKeys : 0) : width - margin - w;
            var ly = align switch
            {
                "min" => areaTop,
                "max" => Math.Max(areaTop, height - margin - h),
                _ => areaTop + Math.Max(0, (height - margin - areaTop - h) / 2),
            };
            box = new Box(x, ly, w, h);
        }
        if (ex?.Legend?.Element(Cx + "offset") is { } off)
        {
            var ox = double.TryParse((string?)off.Attribute("left"), NumberStyles.Float, CultureInfo.InvariantCulture, out var dx) ? dx * width : 0;
            var oy = double.TryParse((string?)off.Attribute("top"), NumberStyles.Float, CultureInfo.InvariantCulture, out var dy) ? dy * height : 0;
            box = box with { X = box.X + ox, Y = box.Y + oy };
        }
        layout.Box = ManualPosition(element, box.W, box.H) ?? box;
        return layout;
    }

    /// <summary>
    /// An entry of an Office 2016 chart's legend: its square key 0.66 s below the top of its line, then its text; in Word
    /// its key of 7.2 pt centered on the line (see WordExKey).
    /// </summary>
    string ExLegendEntry(LegendEntry entry, TextStyle style, double left, double rowCenter)
    {
        var s = style.Size;
        var lineTop = rowCenter - LineHeight(style) / 2;
        var word = slide.Presentation.Word;
        var key = word ? WordExKey : ExKey * s;
        // Excel's keys have the whole line (measured with one of 3 pt).
        var outline = entry.Outline is { Visible: true } o ? Excel ? o with { Join = "miter", MiterLimit = 8 } : o with { WidthEmu = Math.Min(o.WidthEmu, 19050) }
            : Excel && ex!.Layout == "boxWhisker" ? ExcelBoxLine(entry.MarkerIndex)
            // The keys of branches have the line of their parts.
            : Excel && ex!.Layout is "treemap" or "sunburst" ? ExExplicitOutline(ex.VisibleSeries.First().Element.Element(Cx + "spPr")) ?? BranchLine : null;
        return ExcelShaded(entry.Fill, outline, entry.Place, (f, o) => Rect(new Box(left, word ? rowCenter - key / 2 : lineTop + 0.66 * s - key / 2, key, key), f, o, snap: false))
               + text.Label(entry.Text, style, left + (word ? WordExKey + WordExKeyGap : (ExKey + ExKeyGap) * s), lineTop + Ascent(style));
    }

    static XElement C(string name, params object?[] content) => new(Ns.C + name, content);
    static XElement V(string name, object value) => new(Ns.C + name, new XAttribute("val", value));
    static readonly XNamespace Cx = ChartExModel.Cx;

    static XElement Invisible() => new(Ns.C + "spPr", new XElement(Ns.A + "noFill"), new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")));

    /// <summary>The language of the presentation's text (its default text style), for the words Office puts in charts.</summary>
    string PresentationLanguage() =>
        slide.Presentation.DefaultTextStyle?.Descendants(Ns.A + "defRPr").Select(d => d.Str("lang")).FirstOrDefault(l => l != null) ?? "en-US";

    /// <summary>
    /// An element's own shape properties (cx:spPr) as c:spPr, else the style part's for it (cs:categoryAxis …), else
    /// none drawn: chartex parts leave their formatting to the style part.
    /// </summary>
    XElement Shape(XElement? owner, string styleElement) =>
        owner?.Element(Cx + "spPr") is { } own ? new XElement(Ns.C + "spPr", own.Elements())
        : chartStyle?.Element(Ns.Cs + styleElement)?.Element(Ns.Cs + "spPr") is { } styled ? new XElement(Ns.C + "spPr", styled.Elements())
        : Invisible();

    /// <summary>The color a reference of the style part's entry for an element names: that of the place it is drawn for, that of another place, or one of its own.</summary>
    ColorContext StyledPlace(XElement entry, string reference, RgbColor place)
    {
        if (entry.Element(Ns.Cs + reference)?.Elements().FirstOrDefault() is not { } named)
            return colors.WithPlaceholder(place);
        if (named.Name != Ns.Cs + "styleClr")
            return colors.WithPlaceholder(colors.Resolve(named));
        var color = int.TryParse(named.Str("val"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) ? AutoColor(index) : place;
        return colors.WithPlaceholder(named.HasElements ? colors.Resolve(new XElement(Ns.A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')), named.Elements())) : color);
    }

    /// <summary>The fill the style part gives an element that stands for a color: its own, else the theme's it names; null where it has none.</summary>
    Fill? StyledFill(string element, RgbColor place)
    {
        if (chartStyle?.Element(Ns.Cs + element) is not { } entry)
            return null;
        var context = StyledPlace(entry, "fillRef", place);
        if (FillReader.FindFill(entry.Element(Ns.Cs + "spPr")) is { } own)
            return FillReader.Read(own, context, slide.Images(chartPart), slide.ImageSizes(chartPart));
        return (int?)entry.Element(Ns.Cs + "fillRef")?.Attribute("idx") is not (> 0 and var index) ? Fill.None : colors.Theme.FillStyle(index) is { } themed ? slide.ThemedFill(themed, context) : null;
    }

    /// <summary>The line the style part gives an element that stands for a color, as the lowest layer of its outline.</summary>
    (XElement Line, ColorContext Colors)? StyledLine(string element, RgbColor place)
    {
        if (chartStyle?.Element(Ns.Cs + element) is not { } entry)
            return null;
        var line = entry.Element(Ns.Cs + "spPr")?.Element(Ns.A + "ln")
            ?? ((int?)entry.Element(Ns.Cs + "lnRef")?.Attribute("idx") is > 0 and var index ? colors.Theme.LineStyle(index) : null);
        return line == null ? null : (line, StyledPlace(entry, "lnRef", place));
    }

    /// <summary>The outline the style part gives an element that stands for a color; null where it says none.</summary>
    Outline? StyledOutline(string element, RgbColor place) => StyledLine(element, place) is { } styled ? Sharp(OutlineReader.Merge([styled]), styled.Line) : null;

    /// <summary>A line as Excel draws it for the newer kinds: with sharp corners where it does not say how.</summary>
    Outline? Sharp(Outline? line, XElement said) => line != null && Excel && said.Element(Ns.A + "round") == null && said.Element(Ns.A + "bevel") == null ? line with { Join = "miter", MiterLimit = 8 } : line;

    /// <summary>Reads an explicit fill from a cx:spPr element, or null if none is set.</summary>
    Fill? ExExplicitFill(XElement? spPr) =>
        spPr != null && FillReader.FindFill(spPr) is { } fill ? ReadFill(fill) : null;

    /// <summary>Reads an explicit outline from a cx:spPr element, or null if none is set.</summary>
    Outline? ExExplicitOutline(XElement? spPr) => spPr?.Element(Ns.A + "ln") is { } ln ? Sharp(OutlineReader.Merge([(ln, colors)]), ln) : null;

    /// <summary>Resolves a ChartEx point's fill: cx:dataPt/cx:spPr -> cx:series/cx:spPr -> fmtOvr -> classic default.</summary>
    Fill ExPointFill(ChartGroup group, ChartSeries classicSeries, ExSeries exSeries, int pointIndex, int classicPointIndex)
    {
        if (pointIndex >= 0 && ExExplicitFill(exSeries.DataPoint(pointIndex)?.Element(Cx + "spPr")) is { } ptFill)
            return ptFill;
        if (ExExplicitFill(exSeries.Element.Element(Cx + "spPr")) is { } serFill)
            return serFill;
        if (exSeries.FormatIdx is { } fIdx && ex?.FormatOverrides.TryGetValue(fIdx, out var ovr) == true && ExExplicitFill(ovr) is { } ovrFill)
            return ovrFill;
        return PointFill(group, classicSeries, classicPointIndex);
    }

    /// <summary>Resolves a ChartEx point's outline: cx:dataPt/cx:spPr -> cx:series/cx:spPr -> fmtOvr -> classic default.</summary>
    Outline? ExPointOutline(ChartSeries classicSeries, ExSeries exSeries, int pointIndex, int classicPointIndex, Outline? fallback = null)
    {
        if (pointIndex >= 0 && ExExplicitOutline(exSeries.DataPoint(pointIndex)?.Element(Cx + "spPr")) is { } ptLine)
            return ptLine;
        if (ExExplicitOutline(exSeries.Element.Element(Cx + "spPr")) is { } serLine)
            return serLine;
        if (exSeries.FormatIdx is { } fIdx && ex?.FormatOverrides.TryGetValue(fIdx, out var ovr) == true && ExExplicitOutline(ovr) is { } ovrLine)
            return ovrLine;
        return fallback ?? PointOutline(classicSeries, classicPointIndex);
    }

    /// <summary>Resolved per-point data label specification from cx:dataLabels, cx:dataLabel and cx:dataLabelHidden.</summary>
    sealed record ExDataLabelInfo(
        string Text,
        TextStyle Style,
        XElement? SpPr,
        string Pos,
        bool ShowValue,
        bool ShowCategory,
        bool ShowSeries,
        string Separator,
        string Format,
        bool Colored = false,
        (double Left, double Top, double Right, double Bottom) Insets = default);

    /// <summary>Resolves a single point's data label from cx:dataLabels, returning null if hidden or empty.</summary>
    ExDataLabelInfo? ResolveExDataLabel(
        XElement? labels,
        int pointIndex,
        string? seriesName,
        string? categoryName,
        double? rawValue,
        string defaultFormat,
        string defaultPos,
        bool defaultShowValue,
        bool defaultShowCategory,
        double displayUnit = 1,
        string defaultSeparator = ", ")
    {
        if (labels == null)
            return null;
        if (pointIndex >= 0 && labels.Elements(Cx + "dataLabelHidden").Any(h => (int?)h.Attribute("idx") == pointIndex))
            return null;
        var pointOverride = pointIndex >= 0 ? labels.Elements(Cx + "dataLabel").FirstOrDefault(d => (int?)d.Attribute("idx") == pointIndex) : null;

        var vis = pointOverride?.Element(Cx + "visibility") ?? labels.Element(Cx + "visibility");
        static bool Flag(XElement? v, string attr, bool fallback) => (string?)v?.Attribute(attr) is { } s ? s is not ("0" or "false") : fallback;
        var showSer = Flag(vis, "seriesName", false);
        var showCat = Flag(vis, "categoryName", defaultShowCategory);
        var showVal = Flag(vis, "value", defaultShowValue);
        if (!showSer && !showCat && !showVal)
            return null;

        var numFmt = pointOverride?.Element(Cx + "numFmt") ?? labels.Element(Cx + "numFmt");
        var linked = (string?)numFmt?.Attribute("sourceLinked") is "1" or "true";
        var format = numFmt != null && !linked && (string?)numFmt.Attribute("formatCode") is { Length: > 0 } code && !code.Equals("Standard", StringComparison.OrdinalIgnoreCase)
            ? code : defaultFormat;

        var separator = pointOverride?.Element(Cx + "separator")?.Value ?? labels.Element(Cx + "separator")?.Value ?? defaultSeparator;
        var pos = (string?)pointOverride?.Attribute("pos") ?? (string?)labels.Attribute("pos") ?? defaultPos;

        var parts = new List<string>(3);
        if (showSer && !string.IsNullOrEmpty(seriesName))
            parts.Add(seriesName);
        if (showCat && !string.IsNullOrEmpty(categoryName))
            parts.Add(categoryName);
        if (showVal && rawValue is { } val)
            parts.Add(NumberFormat.Format(val / (displayUnit > 0 ? displayUnit : 1), format, culture));
        if (parts.Count == 0)
            return null;

        var txPr = pointOverride?.Element(Cx + "txPr") ?? labels.Element(Cx + "txPr");
        var style = Style(txPr is { } lt ? new XElement(Ns.C + "txPr", lt.Elements()) : null, "dataLabel");
        var spPr = pointOverride?.Element(Cx + "spPr") ?? labels.Element(Cx + "spPr");
        return new ExDataLabelInfo(string.Join(separator, parts), style, spPr, pos, showVal, showCat, showSer, separator, format, Excel && ExcelColored(txPr), Excel ? ExcelInsets(txPr) : default);
    }

    /// <summary>Draws an Office 2016 data label with optional cx:spPr background box and border.</summary>
    string DrawExDataLabel(string label, TextStyle style, XElement? spPr, double x, double topY, double? baselineOverride = null)
    {
        var w = Width(label, style);
        var h = LineHeight(style);
        var bg = "";
        if (spPr != null && (FillReader.FindFill(spPr) != null || spPr.Element(Ns.A + "ln") != null))
        {
            var padX = 2.5;
            var padY = 1.0;
            bg = Area(new XElement(Ns.C + "spPr", spPr.Elements()), new Box(x - padX, topY - padY, w + 2 * padX, h + 2 * padY), snap: false);
        }
        return bg + text.Label(label, style, x, baselineOverride ?? (topY + Ascent(style)));
    }

    /// <summary>Translates cx:dataLabels (and per-point overrides) to classic c:dLbls for histogram/Pareto series.</summary>
    XElement? ClassicDataLabels(XElement? labels, bool defaultValue = true, string defaultPos = "outEnd")
    {
        if (labels == null)
            return null;
        var vis = labels.Element(Cx + "visibility");
        static int Flag(XElement? v, string attr, bool fallback) => ((string?)v?.Attribute(attr) is { } s ? s is not ("0" or "false") : fallback) ? 1 : 0;
        var children = new List<object?>();
        foreach (var ovr in labels.Elements(Cx + "dataLabel"))
        {
            if ((int?)ovr.Attribute("idx") is not { } idx)
                continue;
            var ov = ovr.Element(Cx + "visibility") ?? vis;
            children.Add(C("dLbl", V("idx", idx),
                ovr.Element(Cx + "numFmt") is { } onf ? new XElement(Ns.C + "numFmt",
                    new XAttribute("formatCode", (string?)onf.Attribute("formatCode") ?? "General"),
                    new XAttribute("sourceLinked", (string?)onf.Attribute("sourceLinked") is "1" or "true" ? 1 : 0)) : null,
                ovr.Element(Cx + "spPr") is { } osp ? new XElement(Ns.C + "spPr", osp.Elements()) : null,
                ovr.Element(Cx + "txPr") is { } otx ? new XElement(Ns.C + "txPr", otx.Elements()) : null,
                (string?)ovr.Attribute("pos") is { } opos ? V("dLblPos", opos) : null,
                V("showLegendKey", 0),
                V("showVal", Flag(ov, "value", defaultValue)),
                V("showCatName", Flag(ov, "categoryName", false)),
                V("showSerName", Flag(ov, "seriesName", false)),
                V("showPercent", 0), V("showBubbleSize", 0),
                ovr.Element(Cx + "separator") is { } osep ? C("separator", osep.Value) : null));
        }
        foreach (var hidden in labels.Elements(Cx + "dataLabelHidden"))
        {
            if ((int?)hidden.Attribute("idx") is { } idx)
                children.Add(C("dLbl", V("idx", idx), V("delete", 1)));
        }
        if (labels.Element(Cx + "numFmt") is { } nf)
        {
            children.Add(new XElement(Ns.C + "numFmt",
                new XAttribute("formatCode", (string?)nf.Attribute("formatCode") ?? "General"),
                new XAttribute("sourceLinked", (string?)nf.Attribute("sourceLinked") is "1" or "true" ? 1 : 0)));
        }
        if (labels.Element(Cx + "spPr") is { } lsp)
            children.Add(new XElement(Ns.C + "spPr", lsp.Elements()));
        if (labels.Element(Cx + "txPr") is { } ltx)
            children.Add(new XElement(Ns.C + "txPr", ltx.Elements()));
        children.Add(V("dLblPos", (string?)labels.Attribute("pos") ?? defaultPos));
        children.Add(V("showLegendKey", 0));
        children.Add(V("showVal", Flag(vis, "value", defaultValue)));
        children.Add(V("showCatName", Flag(vis, "categoryName", false)));
        children.Add(V("showSerName", Flag(vis, "seriesName", false)));
        children.Add(V("showPercent", 0));
        children.Add(V("showBubbleSize", 0));
        if (labels.Element(Cx + "separator") is { } sep)
            children.Add(C("separator", sep.Value));
        return C("dLbls", children);
    }

    /// <summary>The text properties of an Office 2016 chart's title: its own, regular where they do not say (classic titles are bold).</summary>
    static XElement RegularText(XElement? txPr)
    {
        var copy = new XElement(Ns.C + "txPr", txPr?.Elements());
        if (copy.Element(Ns.A + "p") == null)
            copy.Add(new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "p"));
        var paragraph = copy.Element(Ns.A + "p")!;
        var pPr = paragraph.Element(Ns.A + "pPr");
        if (pPr == null)
            paragraph.AddFirst(pPr = new XElement(Ns.A + "pPr"));
        var defRPr = pPr.Element(Ns.A + "defRPr");
        if (defRPr == null)
            pPr.Add(defRPr = new XElement(Ns.A + "defRPr"));
        if (defRPr.Attribute("b") == null)
            defRPr.SetAttributeValue("b", "0");
        return copy;
    }

    /// <summary>A classic series of strings and numbers.</summary>
    static XElement Series(int index, string name, IReadOnlyList<string> categories, IReadOnlyList<double?> values, string format, params object?[] extra)
    {
        var count = Math.Max(categories.Count, values.Count);
        return C("ser", V("idx", index), V("order", index),
            C("tx", C("strRef", C("strCache", V("ptCount", 1), C("pt", new XAttribute("idx", 0), C("v", name))))),
            extra,
            C("cat", C("strRef", C("strCache", V("ptCount", count),
                categories.Select((c, i) => C("pt", new XAttribute("idx", i), C("v", c)))))),
            C("val", C("numRef", C("numCache", C("formatCode", format), V("ptCount", count),
                values.Select((v, i) => (v, i)).Where(p => p.v != null)
                    .Select(p => C("pt", new XAttribute("idx", p.i), C("v", p.v!.Value.ToString("R", CultureInfo.InvariantCulture))))))));
    }

    /// <summary>The classic counterpart of a chartex axis: deleted when hidden, its scaling, units, gridlines, tick marks, labels, format and text.</summary>
    XElement Axis(string kind, int id, int cross, string position, XElement? exAxis, bool deleted = false, bool reversed = false,
        string? crossBetween = null, string crosses = "autoZero")
    {
        var scaling = exAxis?.Element(Cx + "valScaling");
        var units = exAxis?.Element(Cx + "units");
        var unitName = (string?)units?.Attribute("unit");
        var content = new List<object?>
        {
            V("axId", id),
            C("scaling", V("orientation", reversed ? "maxMin" : "minMax"),
                double.TryParse((string?)scaling?.Attribute("max"), NumberStyles.Float, CultureInfo.InvariantCulture, out var max) ? V("max", max) : null,
                double.TryParse((string?)scaling?.Attribute("min"), NumberStyles.Float, CultureInfo.InvariantCulture, out var min) ? V("min", min) : null),
            V("delete", deleted || (string?)exAxis?.Attribute("hidden") is "1" or "true" ? 1 : 0),
            V("axPos", position),
        };
        if (exAxis?.Element(Cx + "majorGridlines") is { } major)
            content.Add(C("majorGridlines", Shape(major, "gridlineMajor")));
        if (exAxis?.Element(Cx + "minorGridlines") is { } minor)
            content.Add(C("minorGridlines", Shape(minor, "gridlineMinor")));
        // Its title, Office's words where it has no text, regular unless it says (measured with openxml-sdk's Of16-06:
        // "Achsentitel" along both axes on a German Word).
        if (exAxis?.Element(Cx + "title") is { } title)
        {
            var rich = title.Element(Cx + "tx")?.Element(Cx + "rich");
            var text = title.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v")?.Value;
            if (Excel)
                (rich, text) = (null, ExcelWords(title, culture.TwoLetterISOLanguageName == "de" ? "Achsentitel" : "Axis Title"));
            content.Add(C("title",
                rich != null ? C("tx", new XElement(Ns.C + "rich", rich.Elements()))
                : text != null ? C("tx", C("rich", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "p", new XElement(Ns.A + "r", new XElement(Ns.A + "t", text)))))
                : null,
                V("overlay", 0),
                title.Element(Cx + "spPr") is { } titleSpPr ? new XElement(Ns.C + "spPr", titleSpPr.Elements()) : null,
                RegularText(title.Element(Cx + "txPr"))));
        }
        if (exAxis?.Element(Cx + "numFmt") is { } numFmt)
        {
            var code = (string?)numFmt.Attribute("formatCode") ?? "General";
            if (code.Equals("Standard", StringComparison.OrdinalIgnoreCase))
                code = "General";
            content.Add(new XElement(Ns.C + "numFmt", new XAttribute("formatCode", code),
                new XAttribute("sourceLinked", (string?)numFmt.Attribute("sourceLinked") is "1" or "true" ? 1 : 0)));
        }
        else if (unitName == "percentage")
            content.Add(new XElement(Ns.C + "numFmt", new XAttribute("formatCode", "0%"), new XAttribute("sourceLinked", 0)));
        else
            content.Add(new XElement(Ns.C + "numFmt", new XAttribute("formatCode", "General"), new XAttribute("sourceLinked", 1)));
        content.Add(V("majorTickMark", (string?)exAxis?.Element(Cx + "majorTickMarks")?.Attribute("type") ?? "none"));
        content.Add(V("minorTickMark", (string?)exAxis?.Element(Cx + "minorTickMarks")?.Attribute("type") ?? "none"));
        content.Add(V("tickLblPos", exAxis?.Element(Cx + "tickLabels") != null ? "nextTo" : "none"));
        // Value axes draw a line too, the category axis's where the style part gives them none (measured: D9D9D9
        // along the plot area's left edge).
        var styleElement = kind == "valAx" && chartStyle?.Element(Ns.Cs + "valueAxis")?.Element(Ns.Cs + "spPr") != null ? "valueAxis" : "categoryAxis";
        content.Add(Shape(exAxis, styleElement));
        if (exAxis?.Element(Cx + "txPr") is { } txPr)
            content.Add(new XElement(Ns.C + "txPr", txPr.Elements()));
        content.Add(V("crossAx", cross));
        content.Add(V("crosses", crosses));
        if (kind == "valAx")
        {
            content.Add(V("crossBetween", crossBetween ?? "between"));
            if (double.TryParse((string?)scaling?.Attribute("majorUnit"), NumberStyles.Float, CultureInfo.InvariantCulture, out var majorUnit))
                content.Add(V("majorUnit", majorUnit));
            if (double.TryParse((string?)scaling?.Attribute("minorUnit"), NumberStyles.Float, CultureInfo.InvariantCulture, out var minorUnit))
                content.Add(V("minorUnit", minorUnit));
            if (unitName != null && DisplayUnits.ContainsKey(unitName))
            {
                XElement? lbl = null;
                if (units?.Element(Cx + "unitsLabel") is { } ul)
                {
                    var uRich = ul.Element(Cx + "tx")?.Element(Cx + "rich");
                    var uText = ul.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v")?.Value;
                    lbl = C("dispUnitsLbl",
                        uRich != null ? C("tx", new XElement(Ns.C + "rich", uRich.Elements()))
                        : uText != null ? C("tx", C("rich", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "p", new XElement(Ns.A + "r", new XElement(Ns.A + "t", uText)))))
                        : null,
                        ul.Element(Cx + "spPr") is { } usp ? new XElement(Ns.C + "spPr", usp.Elements()) : null,
                        ul.Element(Cx + "txPr") is { } utx ? new XElement(Ns.C + "txPr", utx.Elements()) : null);
                }
                content.Add(C("dispUnits", V("builtInUnit", unitName), lbl));
            }
        }
        else
        {
            content.Add(V("auto", 1));
            content.Add(V("lblAlgn", "ctr"));
            content.Add(V("lblOffset", 100));
        }
        return new XElement(Ns.C + kind, content);
    }

    /// <summary>
    /// The classic chart a chartex chart is framed by: its title (Office's "Chart Title" where it has no text), legend,
    /// plot surface formatting, color-map override and axes, with the series the frame needs for its legend entries and
    /// value range; the chartex plot itself is set up in <see cref="exAxisPlot"/> or <see cref="exPlot"/>.
    /// </summary>
    XDocument ClassicFrame(ChartExModel chart)
    {
        var language = PresentationLanguage();
        culture = slide.Presentation.Culture;
        // Office's words in charts are in Office's own language, the culture the engine runs with as for its field
        // errors, not the document's (measured with docx/local/bxw-*: "Diagrammtitel" in an en-US document on a German
        // Word; LibreOffice's forum-mso-de-138303 and the Open XML SDK's Of16-01, en-US decks, on a German PowerPoint).
        var german = culture.TwoLetterISOLanguageName == "de";
        chartStyle = Related("chartStyle");
        var plotArea = new XElement(Ns.C + "plotArea", C("layout"));
        var deletedEntries = new List<int>();
        var visible = chart.VisibleSeries;
        var primary = visible.FirstOrDefault();
        var data = primary != null && chart.Data.TryGetValue(primary.DataId, out var first) ? first : new ExData();

        if (primary != null)
        {
            switch (chart.Layout)
            {
                case "waterfall":
                    FrameWaterfall(chart, primary, data, plotArea, deletedEntries, german);
                    break;
                case "funnel":
                    FrameFunnel(chart, primary, data, plotArea);
                    break;
                case "clusteredColumn":
                    FrameHistogram(chart, visible, plotArea, deletedEntries, german);
                    break;
                case "boxWhisker":
                    FrameBoxWhisker(chart, visible, plotArea, deletedEntries);
                    break;
                case "treemap" or "sunburst":
                    FrameHierarchy(chart, primary, data, plotArea);
                    break;
                case "regionMap":
                    FrameRegionMap(chart, primary, data);
                    break;
                default:
                    // Unknown layouts: title and legend only.
                    break;
            }
        }

        // Preserve explicit plot surface / plot area fill & border when specified in cx:plotArea.
        var plotSpPr = chart.PlotArea?.Element(Cx + "plotAreaRegion")?.Element(Cx + "plotSurface")?.Element(Cx + "spPr")
            ?? chart.PlotArea?.Element(Cx + "spPr");
        if (plotSpPr != null)
            plotArea.Add(new XElement(Ns.C + "spPr", plotSpPr.Elements()));

        var space = new XElement(Ns.C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", Ns.C.NamespaceName), new XAttribute(XNamespace.Xmlns + "a", Ns.A.NamespaceName),
            V("lang", language), V("roundedCorners", 0));
        var classic = C("chart");
        if (chart.Title is { } title)
        {
            // Without text of its own the title reads "Chart Title" in Office's language.
            var text = title.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v")?.Value;
            var rich = title.Element(Cx + "tx")?.Element(Cx + "rich");
            if (Excel)
                (rich, text) = (null, ExcelWords(title, german ? "Diagrammtitel" : "Chart Title"));
            classic.Add(C("title",
                rich != null ? C("tx", new XElement(Ns.C + "rich", rich.Elements()))
                : C("tx", C("rich", new XElement(Ns.A + "bodyPr"), new XElement(Ns.A + "p", new XElement(Ns.A + "r",
                    new XElement(Ns.A + "t", text ?? (german ? "Diagrammtitel" : "Chart Title")))))),
                V("overlay", (string?)title.Attribute("overlay") is "1" or "true" ? 1 : 0),
                title.Element(Cx + "spPr") is { } titleSpPr ? new XElement(Ns.C + "spPr", titleSpPr.Elements()) : null,
                RegularText(title.Element(Cx + "txPr"))));
            classic.Add(V("autoTitleDeleted", 0));
        }
        else
            classic.Add(V("autoTitleDeleted", 1));
        classic.Add(plotArea);
        // Region maps draw their color scale or categorical legend themselves (see RegionMap).
        if (chart.Legend is { } legend && chart.Layout != "regionMap")
        {
            classic.Add(C("legend", V("legendPos", (string?)legend.Attribute("pos") ?? "r"),
                deletedEntries.Select(i => C("legendEntry", V("idx", i), V("delete", 1))),
                V("overlay", (string?)legend.Attribute("overlay") is "1" or "true" ? 1 : 0),
                Shape(legend, "legend"),
                legend.Element(Cx + "txPr") is { } legendTxPr ? new XElement(Ns.C + "txPr", legendTxPr.Elements()) : null));
        }
        classic.Add(V("plotVisOnly", 1), V("dispBlanksAs", "gap"));
        space.Add(classic);
        // The chart area has neither fill nor line of the style part's in PowerPoint (measured: no line around
        // PowerPoint's); Word draws the style part's (measured with docx/local/bxw-*: white, outlined 0.75 pt in D9D9D9).
        space.Add(chart.Space.Element(Cx + "spPr") is { } spaceSpPr ? new XElement(Ns.C + "spPr", spaceSpPr.Elements())
            : slide.Presentation.Word ? Shape(null, "chartArea") : Invisible());
        if (chart.Space.Element(Cx + "txPr") is { } spaceTxPr)
            space.Add(new XElement(Ns.C + "txPr", spaceTxPr.Elements()));
        if (chart.Space.Element(Cx + "clrMapOvr") is { } clrMapOvr)
            space.Add(new XElement(Ns.C + "clrMapOvr", clrMapOvr.Attributes().Where(a => !a.IsNamespaceDeclaration)));
        return new XDocument(space);
    }

    // ---------------------------------------------------------------- waterfall

    /// <summary>
    /// A waterfall: every point a bar from the running total, rising (increase) or falling (decrease), the points
    /// listed as subtotals bars from zero to their value (total), connected by lines at the running total; the legend
    /// names the three kinds in the presentation's language (measured: German Office "Anstieg", "Abfall", "Summe").
    /// </summary>
    void FrameWaterfall(ChartExModel chart, ExSeries series, ExData data, XElement plotArea, List<int> deletedEntries, bool german)
    {
        var subtotals = series.LayoutProperties?.Element(Cx + "subtotals")?.Elements(Cx + "idx").Select(e => (int?)e.Attribute("val") ?? -1).ToHashSet() ?? [];
        var values = data.Values;
        var n = data.Count;
        var categories = Enumerable.Range(0, n).Select(data.Category).ToList();
        var bars = new List<(int Index, double From, double To, int Kind)>();
        var running = 0.0;
        for (var i = 0; i < n; i++)
        {
            if (values.ElementAtOrDefault(i) is not { } v)
                continue;
            if (subtotals.Contains(i))
            {
                bars.Add((i, 0, v, 2));
                running = v;
            }
            else
            {
                bars.Add((i, running, running + v, v >= 0 ? 0 : 1));
                running += v;
            }
        }
        var names = german ? new[] { "Anstieg", "Abfall", "Summe" } : new[] { "Increase", "Decrease", "Total" };
        // The three kinds take the colors of four (measured with openxml-sdk's Of16-07: withinLinear).
        paletteSize = 4;
        var catAxis = chart.CategoryAxis(series);
        var valAxis = chart.ValueAxis(series);
        var gap = double.TryParse((string?)catAxis?.Element(Cx + "catScaling")?.Attribute("gapWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out var g) ? g : 0.5;
        // The legend's three kinds as empty bars, the value range as invisible lines through the bars' ends. Excel's keys have
        // the look of the series (measured with its line, which its connector lines have, too).
        var empty = Enumerable.Repeat<double?>(null, n).ToList();
        var look = Excel ? series.Element.Element(Cx + "spPr") : null;
        plotArea.Add(C("barChart", V("barDir", "col"), V("grouping", "clustered"), V("varyColors", 0),
            names.Select((name, k) => Series(k, name, categories, empty, data.Format, look == null ? null : new XElement(Ns.C + "spPr", look.Elements()))),
            V("gapWidth", (int)Math.Round(gap * 100)), V("axId", 1), V("axId", 2)));
        var low = Enumerable.Range(0, n).Select(i => bars.Where(b => b.Index == i).Select(b => (double?)Math.Min(b.From, b.To)).FirstOrDefault()).ToList();
        var high = Enumerable.Range(0, n).Select(i => bars.Where(b => b.Index == i).Select(b => (double?)Math.Max(b.From, b.To)).FirstOrDefault()).ToList();
        plotArea.Add(C("lineChart", V("grouping", "standard"), V("varyColors", 0),
            Series(3, "", categories, low, data.Format, Invisible(), C("marker", V("symbol", "none"))),
            Series(4, "", categories, high, data.Format, Invisible(), C("marker", V("symbol", "none"))),
            V("marker", 0), V("axId", 1), V("axId", 2)));
        deletedEntries.AddRange([3, 4]);
        // Excel's names stand on a line at the plot's foot, also where bars go below zero, which has no line of its own.
        plotArea.Add(Axis("catAx", 1, 2, "b", catAxis, crosses: Excel ? "min" : "autoZero"));
        plotArea.Add(Axis("valAx", 2, 1, "l", valAxis));

        exAxisPlot = (axes, plot) =>
        {
            var category = axes.First(a => !a.Axis.IsValue);
            var value = axes.First(a => a.Axis.IsValue);
            var group = model.Groups.First(gr => gr.IsBar);
            var unit = DisplayUnit(value.Axis);
            var svg = new StringBuilder();
            var over = new StringBuilder();
            var slotWidth = Math.Abs(category.Boundary(1) - category.Boundary(0));
            var barWidth = slotWidth / (1 + gap);
            var labels = series.Element.Element(Cx + "dataLabels");
            // Connector lines at each bar's end over to the next bar: the style part's series lines (measured: D9D9D9).
            var connector = ExExplicitOutline(look) is { Visible: true } line ? line
                : chartStyle?.Element(Ns.Cs + "seriesLine")?.Element(Ns.Cs + "spPr")?.Element(Ns.A + "ln") is { } seriesLine
                ? OutlineReader.Merge([(seriesLine, colors)])
                : new Outline(9525, new SolidFill(RgbColor.FromHex("D9D9D9")), "solid", "flat", "round", 8, "sng");
            var connectors = (string?)series.LayoutProperties?.Element(Cx + "visibility")?.Attribute("connectorLines") is not ("0" or "false");
            for (var k = 0; k < bars.Count; k++)
            {
                var (index, from, to, kind) = bars[k];
                var center = category.Center(index);
                var (y0, y1) = (value.Map(from), value.Map(to));
                var barTop = Math.Min(y0, y1);
                var barBottom = Math.Max(y0, y1);
                var box = new Box(center - barWidth / 2, barTop, barWidth, barBottom - barTop);
                var fill = ExPointFill(group, group.Series[kind], series, index, -1);
                var outline = ExPointOutline(group.Series[kind], series, index, -1);
                // A bar of nothing is a thin line in Excel.
                svg.Append(!Excel ? Rect(box, fill, outline, snap: true) : ExcelShaded(fill, outline, AutoPointColor(group, group.Series[kind], -1), (f, o) => ExcelBar(y0 == y1 ? box with { Y = barTop - 0.3, H = 0.3 } : box, f, o)));
                if (connectors && k + 1 < bars.Count)
                {
                    var next = bars[k + 1];
                    var level = value.Map(to);
                    svg.Append(GridLine(connector, center + barWidth / 2, level, category.Center(next.Index) - barWidth / 2, level));
                }
                if (values.ElementAtOrDefault(index) is { } raw
                    && ResolveExDataLabel(labels, index, series.Name, categories[index], raw, data.Format, "outEnd", defaultShowValue: true, defaultShowCategory: false, displayUnit: unit) is { } dl)
                {
                    if (Excel)
                    {
                        over.Append(ExcelBarLabel(dl, box, to < from, fill, plot));
                        continue;
                    }
                    var (w, h) = (Width(dl.Text, dl.Style), LineHeight(dl.Style));
                    var inside = dl.Pos is "ctr" or "inEnd" or "inBase";
                    var dlStyle = inside ? Contrasting(dl.Style, fill) : dl.Style;
                    var y = dl.Pos switch
                    {
                        "ctr" => (barTop + barBottom - h) / 2,
                        "inEnd" => kind == 1 ? barBottom - h - 2 : barTop + 2,
                        "inBase" => kind == 1 ? barTop + 2 : barBottom - h - 2,
                        "t" => barTop - h,
                        "b" => barBottom,
                        _ => kind == 1 ? barBottom : barTop - h,
                    };
                    var baseline = dl.Pos == "ctr" ? ExCenteredBaseline(dlStyle, (barTop + barBottom) / 2) : (double?)null;
                    svg.Append(DrawExDataLabel(dl.Text, dlStyle, dl.SpPr, center - w / 2, y, baseline));
                }
            }
            return svg.Append(over).ToString();
        };
    }

    // ---------------------------------------------------------------- funnel

    /// <summary>
    /// A funnel: the categories from the top down, each a bar centered across the plot area, as long against the
    /// largest value as its value, the value inside (or beside per dataLabels/@pos); category labels left of the plot area.
    /// </summary>
    void FrameFunnel(ChartExModel chart, ExSeries series, ExData data, XElement plotArea)
    {
        var n = data.Count;
        var categories = Enumerable.Range(0, n).Select(data.Category).ToList();
        var values = data.Values;
        var categoryAxis = chart.CategoryAxis(series) ?? chart.Axis(1) ?? chart.Axis(0);
        var gap = double.TryParse((string?)categoryAxis?.Element(Cx + "catScaling")?.Attribute("gapWidth"),
            NumberStyles.Float, CultureInfo.InvariantCulture, out var g) ? g : 0.06;
        var seriesSpPr = series.Element.Element(Cx + "spPr") is { } sp ? new XElement(Ns.C + "spPr", sp.Elements()) : null;
        plotArea.Add(C("barChart", V("barDir", "bar"), V("grouping", "clustered"), V("varyColors", 0),
            Series(0, series.Name ?? "", categories, Enumerable.Repeat<double?>(null, n).ToList(), data.Format, seriesSpPr),
            V("gapWidth", (int)Math.Round(gap * 100)), V("axId", 1), V("axId", 2)));
        // The category axis carries the funnel's names (axis id 1 in chartex), the value axis is not shown.
        plotArea.Add(Axis("catAx", 1, 2, "l", categoryAxis, reversed: true));
        plotArea.Add(Axis("valAx", 2, 1, "b", null, deleted: true));

        exAxisPlot = (axes, plot) =>
        {
            var category = axes.First(a => !a.Axis.IsValue);
            var group = model.Groups.First(gr => gr.IsBar);
            var svg = new StringBuilder();
            // Excel draws no bars for numbers of zero and less.
            var largest = values.Where(v => v != null).Select(v => Excel ? v!.Value : Math.Abs(v!.Value)).DefaultIfEmpty(0).Max();
            var slot = Math.Abs(category.Boundary(1) - category.Boundary(0));
            var thickness = slot / (1 + gap);
            var labels = series.Element.Element(Cx + "dataLabels");
            var labelPos = (string?)labels?.Attribute("pos") ?? "ctr";
            var maxBarWidth = plot.W;
            if (!Excel && (labels != null && labelPos is "outEnd" or "r" or "l"))
            {
                var maxOutW = 0.0;
                for (var i = 0; i < n; i++)
                {
                    if (values.ElementAtOrDefault(i) is { } v
                        && ResolveExDataLabel(labels, i, series.Name, categories[i], v, data.Format, labelPos, defaultShowValue: true, defaultShowCategory: false) is { } dl)
                        maxOutW = Math.Max(maxOutW, Width(dl.Text, dl.Style));
                }
                if (maxOutW > 0)
                    maxBarWidth = Math.Max(plot.W * 0.55, plot.W - 2 * (maxOutW + 6));
            }
            var middle = plot.X + plot.W / 2;
            for (var i = 0; i < n; i++)
            {
                if (values.ElementAtOrDefault(i) is not { } v || largest <= 0 || Excel && v <= 0)
                    continue;
                var length = Math.Abs(v) / largest * maxBarWidth;
                var center = category.Center(i);
                var fill = ExPointFill(group, group.Series[0], series, i, i);
                var outline = ExPointOutline(group.Series[0], series, i, i);
                var leftX = middle - length / 2;
                var bar = new Box(leftX, center - thickness / 2, length, thickness);
                svg.Append(Excel ? ExcelShaded(fill, outline, AutoPointColor(group, group.Series[0], i), (f, o) => ExcelBar(bar, f, o)) : Rect(bar, fill, outline, snap: true));
                if (ResolveExDataLabel(labels, i, series.Name, categories[i], v, data.Format, "ctr", defaultShowValue: true, defaultShowCategory: false) is { } dl)
                {
                    var labelWidth = Width(dl.Text, dl.Style);
                    var h = LineHeight(dl.Style);
                    if (Excel)
                    {
                        var (roomLeft, roomTop, roomRight, roomBottom) = dl.Insets;
                        // In the bar's middle wherever they are said to stand; those outside its end are shown, too, where
                        // they do not fit into it.
                        var fits = labelWidth + roomLeft + roomRight <= length && h + roomTop + roomBottom <= thickness;
                        if (fits || dl.Pos == "outEnd")
                            svg.Append(ExcelLabel([dl.Text], fits && !dl.Colored ? ExcelOn(dl.Style, fill) : dl.Style, dl.SpPr, middle - (labelWidth + roomLeft + roomRight) / 2, center - (h + roomTop + roomBottom) / 2, labelWidth, dl.Insets));
                    }
                    else if (dl.Pos is "outEnd" or "r")
                    {
                        var x = Math.Min(plot.Right - labelWidth, leftX + length + 4);
                        svg.Append(DrawExDataLabel(dl.Text, dl.Style, dl.SpPr, x, center - h / 2, ExCenteredBaseline(dl.Style, center)));
                    }
                    else if (dl.Pos == "l")
                    {
                        var x = Math.Max(plot.X, leftX - labelWidth - 4);
                        svg.Append(DrawExDataLabel(dl.Text, dl.Style, dl.SpPr, x, center - h / 2, ExCenteredBaseline(dl.Style, center)));
                    }
                    else if (labelWidth <= length)
                    {
                        // Values inside their bars, in white on dark fills (measured: white on the theme's blue), left out
                        // where the bar is shorter than the value.
                        var dlStyle = Contrasting(dl.Style, fill);
                        svg.Append(DrawExDataLabel(dl.Text, dlStyle, dl.SpPr, middle - labelWidth / 2, center - h / 2, ExCenteredBaseline(dlStyle, center)));
                    }
                }
            }
            return svg.ToString();
        };
    }

    // ---------------------------------------------------------------- histograms and Pareto charts

    /// <summary>
    /// A histogram (clusteredColumn with binning) or a column chart of categories, with the Pareto line of a
    /// paretoLine series (the running share of the sorted bars on a second axis from 0 to 100 %). Numbers bin into
    /// intervals of cx:binSize, or cx:binCount ones, else of the width of Scott's normal reference rule, from the
    /// smallest value (or the underflow bin's limit) up, closed on the right (intervalClosed r) or left; their
    /// labels read [a, b], (a, b] or ≤ a and &gt; b for the underflow and overflow bins.
    /// </summary>
    void FrameHistogram(ChartExModel chart, List<ExSeries> visible, XElement plotArea, List<int> deletedEntries, bool german)
    {
        var series = visible.First(s => s.Layout == "clusteredColumn");
        var data = chart.Data.TryGetValue(series.DataId, out var d) ? d : new ExData();
        var binning = series.LayoutProperties?.Element(Cx + "binning");
        var aggregation = series.LayoutProperties?.Element(Cx + "aggregation") != null;
        List<string> categories;
        List<double?> counts;
        var format = data.Format;
        if (binning != null)
        {
            (categories, counts) = Bins(data.Values.Where(v => v != null).Select(v => v!.Value).ToList(), binning, format);
        }
        else if (aggregation || data.Levels.Count > 0)
        {
            // Categories with their values summed (aggregation) or as they are.
            var sums = new List<(string Name, double Sum)>();
            for (var i = 0; i < data.Count; i++)
            {
                var name = data.Category(i);
                var v = data.Values.ElementAtOrDefault(i) ?? 0;
                var existing = sums.FindIndex(s => s.Name == name);
                if (aggregation && existing >= 0)
                    sums[existing] = (name, sums[existing].Sum + v);
                else
                    sums.Add((name, v));
            }
            categories = sums.Select(s => s.Name).ToList();
            counts = sums.Select(s => (double?)s.Sum).ToList();
        }
        else
        {
            categories = Enumerable.Range(0, data.Count).Select(data.Category).ToList();
            counts = data.Values.ToList();
        }
        var pareto = visible.FirstOrDefault(s => s.Layout == "paretoLine");
        var orderMap = Enumerable.Range(0, categories.Count).ToList();
        if (pareto != null)
        {
            // Pareto charts sort their bars, the largest first.
            orderMap = Enumerable.Range(0, categories.Count).OrderByDescending(i => counts[i] ?? double.MinValue).ToList();
            categories = orderMap.Select(i => categories[i]).ToList();
            counts = orderMap.Select(i => counts[i]).ToList();
        }
        var catAxis = chart.CategoryAxis(series);
        var valAxis = chart.ValueAxis(series);
        var gap = double.TryParse((string?)catAxis?.Element(Cx + "catScaling")?.Attribute("gapWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out var g) ? g : 0;
        var dLbls = ClassicDataLabels(series.Element.Element(Cx + "dataLabels"), defaultValue: true, defaultPos: "outEnd");
        var dataPoints = series.Element.Elements(Cx + "dataPt")
            .Where(p => (int?)p.Attribute("idx") is { } idx && idx >= 0 && p.Element(Cx + "spPr") != null)
            .Select(p =>
            {
                var rawIdx = (int)p.Attribute("idx")!;
                // Excel's points are the columns as they stand (measured).
                var mappedIdx = pareto != null && !Excel ? orderMap.IndexOf(rawIdx) : rawIdx;
                return mappedIdx >= 0 ? C("dPt", V("idx", mappedIdx), new XElement(Ns.C + "spPr", p.Element(Cx + "spPr")!.Elements())) : null;
            })
            .Where(e => e != null).ToArray();
        // Excel's columns have no line but that of their style, PowerPoint's one in the ground's color.
        var barSpPr = series.Element.Element(Cx + "spPr") is { } sp
            ? new XElement(Ns.C + "spPr", sp.Elements())
            : Excel && chartStyle?.Element(Ns.Cs + "dataPoint") != null ? null
            : Excel ? new XElement(Ns.C + "spPr", new XElement(Ns.A + "ln", new XElement(Ns.A + "noFill")))
            : new XElement(Ns.C + "spPr", new XElement(Ns.A + "ln", new XAttribute("w", 9525),
                new XElement(Ns.A + "solidFill", new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1")))));
        var barExtras = new List<object?> { barSpPr };
        barExtras.AddRange(dataPoints);
        if (Excel)
            exAxisPlot = (axes, plot) => ExcelColumnLabels(series, axes, plot, categories, counts, gap, binning != null ? "General" : format, binning != null);
        else if (dLbls != null)
            barExtras.Add(dLbls);
        plotArea.Add(C("barChart", V("barDir", "col"), V("grouping", "clustered"), V("varyColors", 0),
            Series(0, series.Name ?? (german ? "Reihe 1" : "Series 1"), categories, counts, binning != null ? "General" : format, barExtras.ToArray()),
            V("gapWidth", (int)Math.Round(gap * 100)), V("axId", 1), V("axId", 2)));
        plotArea.Add(Axis("catAx", 1, 2, "b", catAxis));
        plotArea.Add(Axis("valAx", 2, 1, "l", valAxis));
        if (pareto != null)
        {
            // Excel's legend leaves out what has no name, which the line has none of.
            if (Excel && string.IsNullOrEmpty(pareto.Name))
                deletedEntries.Add(1);
            var total = counts.Sum(c => Math.Abs(c ?? 0));
            var running = 0.0;
            var shares = counts.Select(c => (double?)((running += Math.Abs(c ?? 0)) / (total == 0 ? 1 : total))).ToList();
            var paretoLabels = ClassicDataLabels(pareto.Element.Element(Cx + "dataLabels"), defaultValue: true, defaultPos: "t");
            plotArea.Add(C("lineChart", V("grouping", "standard"), V("varyColors", 0),
                Series(1, pareto.Name ?? (german ? "Reihe 2" : "Series 2"), categories, shares, "0%",
                    pareto.Element.Element(Cx + "spPr") is { } psp ? new XElement(Ns.C + "spPr", psp.Elements()) : null,
                    C("marker", V("symbol", "none")),
                    paretoLabels),
                V("marker", 0), V("axId", 3), V("axId", 4)));
            plotArea.Add(Axis("catAx", 3, 4, "b", null, deleted: true));
            var secAxis = chart.SecondaryValueAxis(pareto);
            var percent = Axis("valAx", 4, 3, "r", secAxis, crosses: "max");
            var sc = percent.Element(Ns.C + "scaling")!;
            if (sc.Element(Ns.C + "max") == null) sc.Add(V("max", 1));
            if (sc.Element(Ns.C + "min") == null) sc.Add(V("min", 0));
            if (secAxis?.Element(Cx + "numFmt") == null)
            {
                percent.Element(Ns.C + "numFmt")?.SetAttributeValue("formatCode", "0%");
                percent.Element(Ns.C + "numFmt")?.SetAttributeValue("sourceLinked", 0);
            }
            plotArea.Add(percent);
        }
    }

    /// <summary>Histogram bins of numbers: their labels and counts.</summary>
    (List<string> Labels, List<double?> Counts) Bins(List<double> values, XElement binning, string format)
    {
        if (values.Count == 0)
            return ([], []);
        var closedRight = (string?)binning.Attribute("intervalClosed") != "l";
        double? Limit(string name) => (string?)binning.Attribute(name) is { } s && s != "auto" && double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;
        var underflow = Limit("underflow");
        var overflow = Limit("overflow");
        var inner = values.Where(v => (underflow == null || (closedRight ? v > underflow : v >= underflow)) && (overflow == null || (closedRight ? v <= overflow : v < overflow))).ToList();
        var min = underflow ?? (inner.Count > 0 ? inner.Min() : values.Min());
        var max = overflow ?? (inner.Count > 0 ? inner.Max() : values.Max());
        double width;
        if (double.TryParse((string?)binning.Element(Cx + "binSize")?.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var size) && size > 0)
            width = size;
        else if (int.TryParse((string?)binning.Element(Cx + "binCount")?.Attribute("val"), out var count) && count > 0)
            width = (max - min) / count;
        else
        {
            // Scott's normal reference rule: 3.5 sample standard deviations over the cube root of the count, to two
            // significant digits (measured: 4.047 gives bins 4 wide, 3.3214 3.3, 2204.8 2200, 0.27623 0.28, 17.505 18).
            var mean = values.Average();
            var deviation = Math.Sqrt(values.Sum(v => (v - mean) * (v - mean)) / Math.Max(1, values.Count - 1));
            width = 3.5 * deviation / Math.Cbrt(values.Count);
            if (width > 0)
            {
                var magnitude = Math.Pow(10, Math.Floor(Math.Log10(width)) - 1);
                width = Math.Round(width / magnitude, MidpointRounding.AwayFromZero) * magnitude;
            }
        }
        if (width <= 0 || double.IsNaN(width))
            width = Math.Max(1, max - min);
        // A file may say any width: more intervals than a chart has dots are made wider.
        const int most = 4096;
        if ((max - min) / width > most)
            width = (max - min) / most;
        var binCount = Math.Max(1, (int)Math.Min(most, Math.Ceiling((max - min) / width - 1e-9)));
        inner.Sort();
        // How many values lie before a bound (or on it), by halving.
        int Before(double bound, bool on)
        {
            var (from, to) = (0, inner.Count);
            while (from < to)
            {
                var middle = (from + to) / 2;
                if (inner[middle] < bound || on && inner[middle] == bound) from = middle + 1;
                else to = middle;
            }
            return from;
        }
        string F(double v) => NumberFormat.Format(v, format, culture);
        // Excel puts a blank after the sign of the open bins, and ends the last one before an overflow bin at its limit
        // ("[42, 50)" of bins 10 wide, "≥ 50").
        var blank = Excel ? " " : "";
        var labels = new List<string>();
        var counts = new List<double?>();
        if (underflow != null)
        {
            labels.Add((closedRight ? "≤" : "<") + blank + F(underflow.Value));
            counts.Add(values.Count(v => closedRight ? v <= underflow : v < underflow));
        }
        for (var b = 0; b < binCount; b++)
        {
            var (lo, hi) = (AxisScale.Clean(min + b * width, width), AxisScale.Clean(min + (b + 1) * width, width));
            var first = b == 0 && underflow == null;
            var last = b == binCount - 1 && overflow == null;
            if (Excel && overflow is { } limit)
                hi = Math.Min(hi, limit);
            var open = closedRight ? (first ? "[" : "(") : "[";
            var close = closedRight ? "]" : (last ? "]" : ")");
            labels.Add($"{open}{F(lo)}, {F(hi)}{close}");
            counts.Add(Math.Max(0, closedRight
                ? Before(last ? Math.Max(hi, max) : hi, true) - Before(lo, !first)
                : Before(hi, last) - Before(lo, false)));
        }
        if (overflow != null)
        {
            labels.Add((closedRight ? ">" : "≥") + blank + F(overflow.Value));
            counts.Add(values.Count(v => closedRight ? v > overflow : v >= overflow));
        }
        return (labels, counts);
    }

    // ---------------------------------------------------------------- box and whisker

    /// <summary>
    /// Box and whisker charts: per category (points sharing a name) and series a box from the first to the third
    /// quartile (exclusive or inclusive method) with the median across, whiskers to the extreme values within 1.5
    /// interquartile ranges, outliers as dots, the mean as a cross (and mean lines, inner points and statistical data
    /// labels where shown), the box in the series' color (or explicit cx:spPr) and its lines that color at 80 %
    /// (measured). The series share the category's width over 1 + gapWidth, a single series filling it, several each
    /// 1 / (1.105 n − 0.0525) of it and 1.105 boxes apart, from its left edge less half their line; caps 0.3 of the
    /// box wide, the mean's cross 6 pt, outliers dots of 3 pt outlined; the category axis at the value axis's minimum,
    /// hidden outliers left out of its range (measured with docx/local/bxw-*).
    /// </summary>
    void FrameBoxWhisker(ChartExModel chart, List<ExSeries> visible, XElement plotArea, List<int> deletedEntries)
    {
        var boxSeries = visible.Where(s => s.Layout == "boxWhisker").ToList();
        if (boxSeries.Count == 0)
            boxSeries = visible;
        var names = new List<string>();
        // Numbers without names are one box in Excel, called 1.
        string NameOf(ExData d, int i) => Excel && d.Levels.Count == 0 ? "1" : d.Category(i);
        foreach (var s in boxSeries)
        {
            if (!chart.Data.TryGetValue(s.DataId, out var d))
                continue;
            for (var i = 0; i < d.Count; i++)
            {
                var name = NameOf(d, i);
                if (!names.Contains(name))
                    names.Add(name);
            }
        }
        var groups = boxSeries.Select(s => chart.Data.TryGetValue(s.DataId, out var d)
            ? names.Select(name => Enumerable.Range(0, d.Count).Where(i => NameOf(d, i) == name && d.Values.ElementAtOrDefault(i) != null)
                .Select(i => d.Values[i]!.Value).OrderBy(v => v).ToList()).ToList()
            : names.Select(_ => new List<double>()).ToList()).ToList();
        var empty = Enumerable.Repeat<double?>(null, names.Count).ToList();
        var format = boxSeries.Select(s => chart.Data.TryGetValue(s.DataId, out var d) ? d.Format : null).FirstOrDefault(f => f != null) ?? "General";
        var catAxis = chart.CategoryAxis(boxSeries[0]);
        var valAxis = chart.ValueAxis(boxSeries[0]);
        var gap = double.TryParse((string?)catAxis?.Element(Cx + "catScaling")?.Attribute("gapWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out var g) ? g : 1;
        plotArea.Add(C("barChart", V("barDir", "col"), V("grouping", "clustered"), V("varyColors", 0),
            boxSeries.Select((s, k) => Series(k, s.Name ?? $"{k + 1}", names, empty, format,
                s.Element.Element(Cx + "spPr") is { } sp ? new XElement(Ns.C + "spPr", sp.Elements()) : null)),
            V("gapWidth", (int)Math.Round(gap * 100)), V("axId", 1), V("axId", 2)));
        // Each box's statistics, and the values it shows: its whiskers' and box's, outliers and inner points where
        // shown, the mean where its cross or line is.
        var stats = boxSeries.Select((s, k) =>
        {
            var layout = s.LayoutProperties;
            var visibility = layout?.Element(Cx + "visibility");
            bool Shown(string name, bool fallback) => (string?)visibility?.Attribute(name) is { } v ? v is "1" or "true" : fallback;
            var inclusive = (string?)layout?.Element(Cx + "statistics")?.Attribute("quartileMethod") == "inclusive";
            return groups[k].Select(values =>
            {
                if (values.Count == 0)
                    return null;
                var (q1, median, q3) = (Quartile(values, 0.25, inclusive), Quartile(values, 0.5, inclusive), Quartile(values, 0.75, inclusive));
                var iqr = q3 - q1;
                var inside = values.Where(v => v >= q1 - 1.5 * iqr && v <= q3 + 1.5 * iqr).ToList();
                var outliers = values.Where(v => v < q1 - 1.5 * iqr || v > q3 + 1.5 * iqr).ToList();
                var (lowWhisker, highWhisker) = inside.Count > 0 ? (inside.Min(), inside.Max()) : (q1, q3);
                var shown = new List<double> { lowWhisker, highWhisker, q1, q3 };
                if (Shown("outliers", true))
                    shown.AddRange(outliers);
                if (Shown("meanMarker", true) || Shown("meanLine", false))
                    shown.Add(values.Average());
                return new BoxStats(q1, median, q3, lowWhisker, highWhisker, values.Average(), inside, outliers, shown.Min(), shown.Max());
            }).ToList();
        }).ToList();
        var low = names.Select((_, i) => stats.Select(s => s[i]?.Low).Where(v => v != null).DefaultIfEmpty(null).Min()).ToList();
        var high = names.Select((_, i) => stats.Select(s => s[i]?.High).Where(v => v != null).DefaultIfEmpty(null).Max()).ToList();
        var count = boxSeries.Count;
        paletteSize = count;
        plotArea.Add(C("lineChart", V("grouping", "standard"), V("varyColors", 0),
            Series(count, "", names, low, format, Invisible(), C("marker", V("symbol", "none"))),
            Series(count + 1, "", names, high, format, Invisible(), C("marker", V("symbol", "none"))),
            V("marker", 0), V("axId", 1), V("axId", 2)));
        deletedEntries.AddRange([count, count + 1]);
        plotArea.Add(Axis("catAx", 1, 2, "b", catAxis, crosses: "min"));
        plotArea.Add(Axis("valAx", 2, 1, "l", valAxis));

        exAxisPlot = (axes, plot) =>
        {
            var category = axes.First(a => !a.Axis.IsValue);
            var value = axes.First(a => a.Axis.IsValue);
            var group = model.Groups.First(gr => gr.IsBar);
            var unit = DisplayUnit(value.Axis);
            var svg = new StringBuilder();
            var labelSvg = new StringBuilder();
            var share = Math.Abs(category.Boundary(1) - category.Boundary(0)) / (1 + gap);
            var boxWidth = count == 1 ? share : share / (1.105 * count - 0.0525);
            for (var k = 0; k < count; k++)
            {
                var exSeries = boxSeries[k];
                var visibility = exSeries.LayoutProperties?.Element(Cx + "visibility");
                bool Shown(string name, bool fallback) => (string?)visibility?.Attribute(name) is { } v ? v is "1" or "true" : fallback;
                var seriesFill = ExPointFill(group, group.Series[k], exSeries, -1, -1);
                var seriesColor = Fill.MainColor(seriesFill) ?? RgbColor.Black;
                var defaultDark = new RgbColor(seriesColor.R * 0.8, seriesColor.G * 0.8, seriesColor.B * 0.8, seriesColor.A);
                var seriesLine = ExExplicitOutline(exSeries.Element.Element(Cx + "spPr")) is { Visible: true } customLn
                    ? customLn
                    : Excel ? ExcelBoxLine(k)
                    : new Outline(9525, new SolidFill(defaultDark), "solid", "flat", "miter", 8, "sng");
                var labels = exSeries.Element.Element(Cx + "dataLabels");
                var seriesFormat = chart.Data.TryGetValue(exSeries.DataId, out var sd) ? sd.Format : format;
                var means = new List<(double X, double Y)?>();
                var points = 0;
                for (var i = 0; i < names.Count; i++)
                {
                    if (stats[k][i] is not { } box)
                    {
                        means.Add(null);
                        continue;
                    }
                    // Excel's boxes have no looks of their own: its points are their numbers (see ExcelBoxLabels).
                    var fill = ExPointFill(group, group.Series[k], exSeries, Excel ? -1 : i, -1);
                    var ptColor = Fill.MainColor(fill) ?? seriesColor;
                    var line = !Excel && ExExplicitOutline(exSeries.DataPoint(i)?.Element(Cx + "spPr")) is { Visible: true } ptLn
                        ? ptLn
                        : Excel || ReferenceEquals(fill, seriesFill) ? seriesLine
                        : new Outline(9525, new SolidFill(new RgbColor(ptColor.R * 0.8, ptColor.G * 0.8, ptColor.B * 0.8, ptColor.A)), "solid", "flat", "miter", 8, "sng");
                    var start = Math.Min(category.Boundary(i), category.Boundary(i + 1));
                    var left = start + (Math.Abs(category.Boundary(i + 1) - category.Boundary(i)) - share) / 2 - line.WidthEmu / 12700 / 2 + 1.105 * boxWidth * k;
                    var center = left + boxWidth / 2;
                    var (y1, y3) = (value.Map(box.Q1), value.Map(box.Q3));
                    var capHalf = 0.15 * boxWidth;
                    // Whiskers with their caps, then the box over them, the median across it.
                    svg.Append(GridLine(line, center, value.Map(box.HighWhisker), center, Math.Min(y1, y3)));
                    svg.Append(GridLine(line, center, Math.Max(y1, y3), center, value.Map(box.LowWhisker)));
                    svg.Append(GridLine(line, center - capHalf, value.Map(box.HighWhisker), center + capHalf, value.Map(box.HighWhisker)));
                    svg.Append(GridLine(line, center - capHalf, value.Map(box.LowWhisker), center + capHalf, value.Map(box.LowWhisker)));
                    var middle = new Box(left, Math.Min(y1, y3), boxWidth, Math.Abs(y3 - y1));
                    svg.Append(Excel ? ExcelShaded(fill, line, AutoPointColor(group, group.Series[k], -1), (f, o) => ExcelBar(middle, f, o, middle: true)) : Rect(middle, fill, line, snap: true));
                    svg.Append(GridLine(line, left, value.Map(box.Median), left + boxWidth, value.Map(box.Median)));
                    means.Add((center, value.Map(box.Mean)));
                    if (Shown("meanMarker", true))
                    {
                        const double r = 3;
                        var (mx, my) = (center, value.Map(box.Mean));
                        svg.Append($"<path d=\"M{Px(mx - r)} {Px(my - r)}L{Px(mx + r)} {Px(my + r)}M{Px(mx - r)} {Px(my + r)}L{Px(mx + r)} {Px(my - r)}\" fill=\"none\"{paint.Stroke(line, 0, 0, defs)}/>");
                    }
                    const double dot = 3;
                    if (Shown("outliers", true))
                    {
                        foreach (var o in box.Outliers)
                            svg.Append($"<circle cx=\"{Px(center)}\" cy=\"{Px(value.Map(o))}\" r=\"{Px(dot / 2)}\"{paint.Fill(fill, 0, 0, defs)}{paint.Stroke(line, 0, 0, defs)}/>");
                    }
                    if (Shown("nonoutliers", false))
                    {
                        foreach (var o in Excel ? box.Inside.Where(v => v != box.LowWhisker && v != box.HighWhisker) : [])
                            svg.Append($"<circle cx=\"{Px(center)}\" cy=\"{Px(value.Map(o))}\" r=\"{Px(dot / 2)}\"{paint.Fill(fill, 0, 0, defs)}{paint.Stroke(line, 0, 0, defs)}/>");
                        foreach (var o in Excel ? [] : box.Inside)
                            svg.Append($"<circle cx=\"{Px(center)}\" cy=\"{Px(value.Map(o))}\" r=\"{Px(dot / 2 + 0.5)}\" fill=\"none\"{paint.Stroke(line, 0, 0, defs)}/>");
                    }
                    if (Excel)
                    {
                        labelSvg.Append(ExcelBoxLabels(exSeries, points, names[i], box, Shown("meanMarker", true), Shown("outliers", true), Shown("nonoutliers", false), seriesFormat, value, plot, center, boxWidth / 2, capHalf));
                        points += box.Inside.Count + box.Outliers.Count + 4;
                    }
                    else if (labels != null && ResolveExDataLabel(labels, i, exSeries.Name, names[i], box.Median, seriesFormat, "r", defaultShowValue: true, defaultShowCategory: false, displayUnit: unit) is { } dl)
                    {
                        // Statistical data labels beside the box: High Whisker, Q3, Median, Mean (if shown), Q1, Low Whisker,
                        // and Outliers (if shown), deduplicated and nudged vertically to prevent overlap.
                        var keyValues = new List<double> { box.HighWhisker, box.Q3, box.Median, box.Q1, box.LowWhisker };
                        if (Shown("meanMarker", true))
                            keyValues.Add(box.Mean);
                        if (Shown("outliers", true))
                            keyValues.AddRange(box.Outliers);
                        var lh = LineHeight(dl.Style);
                        var placedY = new List<double>();
                        var placeLeft = dl.Pos == "l" || (count > 1 && k == 0 && dl.Pos == "r");
                        var lx = left + boxWidth + 3;
                        foreach (var kv in keyValues.OrderByDescending(v => v))
                        {
                            var y = value.Map(kv);
                            if (placedY.Any(py => Math.Abs(py - y) < lh * 0.85))
                                continue;
                            placedY.Add(y);
                            var scaled = kv / (unit > 0 ? unit : 1);
                            if (dl.Format == "General")
                                scaled = Math.Round(scaled, 2);
                            var txt = NumberFormat.Format(scaled, dl.Format, culture);
                            var tx = placeLeft ? left - Width(txt, dl.Style) - 3 : lx;
                            labelSvg.Append(DrawExDataLabel(txt, dl.Style, dl.SpPr, tx, y - lh / 2, ExCenteredBaseline(dl.Style, y)));
                        }
                    }
                }
                if (Shown("meanLine", false))
                {
                    var line = means.Where(m => m != null).Select(m => m!.Value).ToList();
                    if (line.Count > 1)
                        svg.Append($"<path d=\"{string.Concat(line.Select((p, j) => (j == 0 ? "M" : "L") + Px(p.X) + " " + Px(p.Y)))}\" fill=\"none\"{paint.Stroke(seriesLine, 0, 0, defs)}/>");
                }
            }
            return svg.Append(labelSvg).ToString();
        };
    }

    /// <summary>
    /// A box's statistics: its quartiles, whiskers and mean, the values within and beyond its whiskers, and the range
    /// of what it shows.
    /// </summary>
    sealed record BoxStats(double Q1, double Median, double Q3, double LowWhisker, double HighWhisker, double Mean,
        List<double> Inside, List<double> Outliers, double Low, double High);

    /// <summary>A quartile like Excel's QUARTILE.EXC (between n + 1 ranks) or QUARTILE.INC (between n − 1 ranks).</summary>
    static double Quartile(List<double> sorted, double q, bool inclusive)
    {
        var n = sorted.Count;
        if (n == 1)
            return sorted[0];
        var rank = inclusive ? (n - 1) * q : (n + 1) * q - 1;
        rank = Math.Clamp(rank, 0, n - 1);
        var lower = (int)Math.Floor(rank);
        var upper = Math.Min(n - 1, lower + 1);
        return sorted[lower] + (sorted[upper] - sorted[lower]) * (rank - lower);
    }

    // ---------------------------------------------------------------- treemaps and sunbursts

    /// <summary>A node of a treemap's or sunburst's hierarchy.</summary>
    sealed class HierarchyNode
    {
        public required string Name { get; init; }
        public int Depth { get; init; }
        public int Point { get; set; } = -1;
        public double Size { get; set; }

        /// <summary>What a branch with others below it has itself (see ExcelHierarchy).</summary>
        public double Own { get; set; }

        /// <summary>The number of the point it is for Excel, and what it is a part of (see ExcelHierarchy).</summary>
        public int Number { get; set; } = -1;
        public HierarchyNode? Above { get; set; }
        public int Branch { get; set; }
        public List<HierarchyNode> Children { get; } = [];
    }

    /// <summary>The hierarchy of the category levels (the top level first), sizes summed upwards; empty names skip a level.</summary>
    static HierarchyNode Hierarchy(ExData data)
    {
        var root = new HierarchyNode { Name = "", Depth = 0 };
        var values = data.Values;
        var levels = data.Levels.AsEnumerable().Reverse().ToList();
        for (var i = 0; i < data.Count; i++)
        {
            var node = root;
            var path = levels.Select(l => i < l.Count ? l[i] : null).Where(name => !string.IsNullOrEmpty(name)).ToList();
            for (var d = 0; d < path.Count; d++)
            {
                var child = node.Children.FirstOrDefault(c => c.Name == path[d] && c.Point < 0 && d < path.Count - 1);
                if (child == null || d == path.Count - 1)
                {
                    child = new HierarchyNode { Name = path[d]!, Depth = d + 1 };
                    node.Children.Add(child);
                }
                node = child;
            }
            node.Point = i;
            node.Size = Math.Max(0, values.ElementAtOrDefault(i) ?? 0);
        }
        double Sum(HierarchyNode n) => n.Children.Count == 0 ? n.Size : n.Size = n.Children.Sum(Sum);
        Sum(root);
        for (var b = 0; b < root.Children.Count; b++)
        {
            void Mark(HierarchyNode n) { n.Branch = b; n.Children.ForEach(Mark); }
            Mark(root.Children[b]);
        }
        return root;
    }

    /// <summary>A treemap or sunburst: no axes, a legend of the top-level branches (pie-style entries), the plot drawn here.</summary>
    void FrameHierarchy(ChartExModel chart, ExSeries series, ExData data, XElement plotArea)
    {
        var root = Excel ? ExcelHierarchy(data, chart.Layout == "sunburst") : Hierarchy(data);
        // A part without a look of its own takes that of the branch it belongs to, and that of the series.
        var usual = series.Element.Element(Cx + "spPr");
        IEnumerable<XElement> Looks(HierarchyNode? node)
        {
            for (; node is { Number: >= 0 }; node = node.Above)
            {
                if (series.DataPoint(node.Number)?.Element(Cx + "spPr") is { } look)
                    yield return look;
            }
        }
        // The legend shows the looks of the branches.
        XElement? BranchLook(HierarchyNode branch)
        {
            var looks = Looks(branch).Append(usual).OfType<XElement>().ToList();
            var pieces = new[] { looks.Select(FillReader.FindFill).FirstOrDefault(f => f != null), looks.Select(l => l.Element(Ns.A + "ln")).FirstOrDefault(l => l != null) }.OfType<XElement>().ToList();
            return pieces.Count > 0 ? new XElement(Ns.C + "spPr", pieces) : null;
        }
        // Where nothing has a name, Excel's legend says "Verzweigung1" and so on; the English word is not measured.
        var branches = root.Children.Select(c => Excel && data.Levels.Count == 0 ? (culture.TwoLetterISOLanguageName == "de" ? "Verzweigung" : "Branch") + c.Name : c.Name).ToList();
        plotArea.Add(C("pieChart", V("varyColors", 1),
            Series(0, series.Name ?? "", branches, branches.Select(_ => (double?)1).ToList(), "General",
                Excel ? root.Children.Select((c, i) => BranchLook(c) is { } look ? C("dPt", V("idx", i), look) : null).OfType<XElement>().ToArray() : []),
            V("firstSliceAng", 0)));
        var labels = series.Element.Element(Cx + "dataLabels");
        var sunburst = chart.Layout == "sunburst";
        exPlot = plot =>
        {
            var labelStyle = Style(labels?.Element(Cx + "txPr") is { } lt ? new XElement(Ns.C + "txPr", lt.Elements()) : null, "dataLabel");
            var group = model.Groups.First();
            // Optional continuous colorVal or categorical colorStr dimension on hierarchical charts.
            var hasColorVal = data.Numbers.TryGetValue("colorVal", out var colorVals) && colorVals.Any(v => v != null);
            var colorScale = hasColorVal ? ReadValueColorScale(series, colorVals!.Where(v => v != null).Select(v => v!.Value).ToList()) : null;
            var colorCats = data.ColorCategories.Count > 0 ? data.ColorCategories.Where(c => !string.IsNullOrEmpty(c)).Distinct().ToList() : null;
            Fill NodeFill(HierarchyNode node)
            {
                if (Excel && Looks(node).Select(ExExplicitFill).FirstOrDefault(f => f != null) is { } own)
                    return own;
                if (!Excel && node.Point >= 0 && ExExplicitFill(series.DataPoint(node.Point)?.Element(Cx + "spPr")) is { } ptFill)
                    return ptFill;
                if (node.Point >= 0 && colorScale != null && node.Point < colorVals!.Count && colorVals[node.Point] is { } cv)
                    return new SolidFill(colorScale.Map(cv));
                if (node.Point >= 0 && colorCats != null && node.Point < data.ColorCategories.Count && data.ColorCategories[node.Point] is { Length: > 0 } cc)
                    return PointFill(group, group.Series[0], colorCats.IndexOf(cc));
                if (ExExplicitFill(usual) is { } serFill)
                    return serFill;
                return PointFill(group, group.Series[0], node.Branch);
            }
            var defaultBorder = chartStyle?.Element(Ns.Cs + "dataPoint")?.Element(Ns.Cs + "spPr")?.Element(Ns.A + "ln") is { } styleLine
                ? OutlineReader.Merge([(ResolvePlaceholder(styleLine), colors)])
                : BranchLine;
            Outline? BranchBorder(HierarchyNode node) => Excel ? StyledOutline("dataPoint", AutoPointColor(group, group.Series[0], node.Branch)) : null;
            Outline NodeBorder(HierarchyNode node) =>
                (Excel ? Looks(node).Select(ExExplicitOutline).FirstOrDefault(o => o != null) : node.Point >= 0 ? ExExplicitOutline(series.DataPoint(node.Point)?.Element(Cx + "spPr")) : null)
                ?? ExExplicitOutline(usual)
                ?? BranchBorder(node)
                ?? defaultBorder!;
            string? LeafLabel(HierarchyNode node)
            {
                if (labels == null)
                    return null;
                var dl = ResolveExDataLabel(labels, node.Point, series.Name, node.Name, node.Size, data.Format,
                    sunburst ? "ctr" : "inEnd", defaultShowValue: false, defaultShowCategory: true, defaultSeparator: "\n");
                return dl?.Text;
            }
            TextStyle NodeLabelStyle(HierarchyNode node)
            {
                if (node.Point >= 0 && labels?.Elements(Cx + "dataLabel").FirstOrDefault(d => (int?)d.Attribute("idx") == node.Point)?.Element(Cx + "txPr") is { } ptTx)
                    return Style(new XElement(Ns.C + "txPr", ptTx.Elements()), "dataLabel");
                return labelStyle;
            }
            if (Excel)
            {
                // A branch says the series and its name as its cells do, but no value, in a sunburst only one of its own. A
                // single label with letters of its own is shown only where they have a text, whatever that says (measured; at
                // bars it is shown without one, too).
                ExcelPartLabel? Label(HierarchyNode node)
                {
                    if (labels?.Elements(Cx + "dataLabel").FirstOrDefault(d => (int?)d.Attribute("idx") == node.Number) ?.Element(Cx + "txPr") is { } letters && !letters.Descendants(Ns.A + "r").Any())
                        return null;
                    return ResolveExDataLabel(labels, node.Number, series.Name, node.Name, node.Children.Count == 0 || sunburst && node.Point >= 0 ? node.Own : null,
                        data.Format, "ctr", defaultShowValue: false, defaultShowCategory: true) is { } label ? new ExcelPartLabel(label.Text, label.Style, label.Colored, label.SpPr, label.Insets) : null;
                }
                var widest = series.Element.Elements(Cx + "dataPt").Select(p => p.Element(Cx + "spPr")).Append(usual).Max(look => ExExplicitOutline(look) is { Visible: true } line ? line.WidthEmu / 12700 : 0.0);
                var parts = new ExcelParts(NodeFill, n => Looks(n).Append(usual).Select(ExExplicitFill).FirstOrDefault(f => f != null), NodeBorder, n => Looks(n).Any(), Label, n => AutoPointColor(group, group.Series[0], n.Branch),
                    0.75 - Math.Clamp(widest / 2 - 0.42, 0, Math.Min(plot.W, plot.H) / 4));
                return sunburst ? ExcelSunburst(root, plot, parts)
                    : ExcelTreemap(root, plot, parts, ExcelCuts(labels?.Element(Cx + "txPr")), (string?)series.LayoutProperties?.Element(Cx + "parentLabelLayout")?.Attribute("val") ?? "overlapping");
            }
            var showParentNames = labels != null && (string?)labels.Element(Cx + "visibility")?.Attribute("categoryName") is not ("0" or "false");
            return sunburst
                ? Sunburst(root, plot, NodeFill, NodeBorder, LeafLabel, showParentNames, NodeLabelStyle, labelStyle)
                : Treemap(root, plot, NodeFill, NodeBorder, LeafLabel, showParentNames, NodeLabelStyle, labelStyle,
                    (string?)series.LayoutProperties?.Element(Cx + "parentLabelLayout")?.Attribute("val") ?? "overlapping");
        };
    }

    /// <summary>The line of the parts of treemaps and sunbursts where no style says another.</summary>
    static readonly Outline BranchLine = new(19050, new SolidFill(RgbColor.White), "solid", "flat", "miter", 8, "sng");

    /// <summary>The style part's placeholder color (phClr) as white: the outlines of treemaps and sunbursts.</summary>
    static XElement ResolvePlaceholder(XElement line)
    {
        var copy = new XElement(line);
        foreach (var placeholder in copy.Descendants(Ns.A + "schemeClr").Where(c => c.Str("val") == "phClr"))
            placeholder.SetAttributeValue("val", "bg1");
        return copy;
    }

    /// <summary>
    /// A squarified treemap (Bruls, Huizing and van Wijk): the children of every node, the largest first, in rows
    /// along the shorter side of the space left; leaves filled by their top-level branch (or per-point override) with
    /// their names/values at the bottom left (multi-line wrapped leaves centered), the branches' names at their top
    /// left (parentLabelLayout overlapping) or in a gray banner above their children (banner, a line and 3.6 pt insets
    /// high); names 3.6 pt inside, wrapped (words longer than a line broken between characters) and left out where
    /// they do not fit (measured).
    /// </summary>
    string Treemap(HierarchyNode root, Box plot, Func<HierarchyNode, Fill> fill, Func<HierarchyNode, Outline> border,
        Func<HierarchyNode, string?> leafLabel, bool showParentNames, Func<HierarchyNode, TextStyle> nodeStyle, TextStyle baseStyle, string parentLabels)
    {
        const double inset = 3.6;
        var svg = new StringBuilder();
        var labels = new StringBuilder();
        var baseLineHeight = LineHeight(baseStyle);
        void Layout(HierarchyNode node, Box box)
        {
            if (node.Children.Count == 0)
            {
                svg.Append(Rect(box, fill(node), border(node), snap: true));
                if (leafLabel(node) is { Length: > 0 } textLabel)
                    DrawCellText(textLabel, box, bottom: true, nodeStyle(node));
                return;
            }
            // Only the top-level parents are named (measured): over their first child, or in a banner above them.
            if (node.Depth == 1 && showParentNames && parentLabels != "none")
            {
                if (parentLabels == "banner")
                {
                    var banner = Math.Min(box.H, baseLineHeight + 2 * inset);
                    var gray = new SolidFill(colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1"), new XElement(Ns.A + "lumMod", new XAttribute("val", "65000")))));
                    svg.Append(Rect(box with { H = banner }, gray, border(node), snap: true));
                    DrawCellText(node.Name, box with { H = banner }, bottom: false, baseStyle);
                    box = box with { Y = box.Y + banner, H = Math.Max(0, box.H - banner) };
                }
                else
                {
                    DrawCellText(node.Name, box, bottom: false, baseStyle);
                }
            }
            var children = node.Children.Where(c => c.Size > 0).OrderByDescending(c => c.Size).ToList();
            foreach (var (child, childBox) in Squarify(children, box))
                Layout(child, childBox);
        }
        void DrawCellText(string content, Box box, bool bottom, TextStyle style)
        {
            var lineHeight = LineHeight(style);
            var lines = new List<string>();
            foreach (var segment in content.Split('\n'))
            {
                var wrapped = WrapCharacters(segment, style, box.W - 2 * inset);
                if (wrapped.Count == 0)
                    return;
                lines.AddRange(wrapped);
            }
            if (lines.Count == 0 || lines.Count * lineHeight > box.H - 2 * inset + 0.5)
                return;
            var y = bottom ? box.Bottom - inset - lines.Count * lineHeight : box.Y + inset;
            // Single-line labels align left at inset; multi-line wrapped leaf labels center horizontally (measured on chartex #7).
            var centerLines = bottom && lines.Count > 1 && !content.Contains('\n');
            foreach (var line in lines)
            {
                var x = centerLines ? box.X + (box.W - Width(line, style)) / 2 : box.X + inset;
                labels.Append(text.Label(line, style, x, y + Ascent(style)));
                y += lineHeight;
            }
        }
        Layout(root, plot);
        return svg.Append(labels).ToString();
    }

    /// <summary>
    /// A label's words in lines at most <paramref name="max"/> wide; a word longer than a line is broken between
    /// characters (measured: "Verzweigung 1" in a 34.5 pt ring reads "Verzw", "eigung", "1"); none where not even a
    /// character fits.
    /// </summary>
    static List<string> WrapCharacters(string label, TextStyle style, double max)
    {
        var lines = new List<string>();
        var line = "";
        foreach (var word in label.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            var candidate = line.Length == 0 ? word : line + " " + word;
            if (Width(candidate, style) <= max)
            {
                line = candidate;
                continue;
            }
            if (line.Length > 0)
                lines.Add(line);
            var rest = word;
            while (rest.Length > 1 && Width(rest, style) > max)
            {
                var take = 1;
                while (take < rest.Length && Width(rest[..(take + 1)], style) <= max)
                    take++;
                if (Width(rest[..take], style) > max)
                    return [];
                lines.Add(rest[..take]);
                rest = rest[take..];
            }
            if (Width(rest, style) > max)
                return [];
            line = rest;
        }
        if (line.Length > 0)
            lines.Add(line);
        return lines;
    }

    /// <summary>Squarified rows: children placed along the shorter side as long as the worst aspect ratio improves.</summary>
    static List<(HierarchyNode Node, Box Box)> Squarify(List<HierarchyNode> children, Box box)
    {
        var result = new List<(HierarchyNode, Box)>();
        var total = children.Sum(c => c.Size);
        if (total <= 0)
            return result;
        var scale = box.W * box.H / total;
        var remaining = box;
        var queue = new Queue<HierarchyNode>(children);
        var row = new List<HierarchyNode>();
        double Worst(List<HierarchyNode> nodes, double side)
        {
            var area = nodes.Sum(n => n.Size * scale);
            if (area <= 0 || side <= 0)
                return double.MaxValue;
            var thickness = area / side;
            return nodes.Max(n => Math.Max(n.Size * scale / thickness / thickness, thickness * thickness / (n.Size * scale)));
        }
        void Place()
        {
            var area = row.Sum(n => n.Size * scale);
            if (remaining.W >= remaining.H)
            {
                // A column at the left of the remaining space.
                var w = remaining.H > 0 ? area / remaining.H : 0;
                var y = remaining.Y;
                foreach (var n in row)
                {
                    var h = w > 0 ? n.Size * scale / w : 0;
                    result.Add((n, new Box(remaining.X, y, w, h)));
                    y += h;
                }
                remaining = new Box(remaining.X + w, remaining.Y, Math.Max(0, remaining.W - w), remaining.H);
            }
            else
            {
                var h = remaining.W > 0 ? area / remaining.W : 0;
                var x = remaining.X;
                foreach (var n in row)
                {
                    var w = h > 0 ? n.Size * scale / h : 0;
                    result.Add((n, new Box(x, remaining.Y, w, h)));
                    x += w;
                }
                remaining = new Box(remaining.X, remaining.Y + h, remaining.W, Math.Max(0, remaining.H - h));
            }
            row.Clear();
        }
        while (queue.Count > 0)
        {
            var next = queue.Peek();
            var side = Math.Min(remaining.W, remaining.H);
            if (row.Count == 0 || Worst([.. row, next], side) <= Worst(row, side))
            {
                row.Add(queue.Dequeue());
                continue;
            }
            Place();
        }
        if (row.Count > 0)
            Place();
        return result;
    }

    /// <summary>
    /// A sunburst: rings from the hole (as wide as a ring) outwards, the top-level branches innermost, every node an
    /// arc of its parent's angle in the share of its size, the largest first clockwise from the top, in the ring of its
    /// level (measured: leaves of shallower branches leave the outer rings empty). Names (and optional leaf values) run
    /// along the ray through the middle of their arc, never upside down, wrapped to the ring's width less 1.5 pt and
    /// left out where their lines with 3.6 pt insets are longer than the arc through their middle.
    /// </summary>
    string Sunburst(HierarchyNode root, Box plot, Func<HierarchyNode, Fill> fill, Func<HierarchyNode, Outline> border,
        Func<HierarchyNode, string?> leafLabel, bool showParentNames, Func<HierarchyNode, TextStyle> nodeStyle, TextStyle baseStyle)
    {
        var depth = 0;
        void Measure(HierarchyNode n) { depth = Math.Max(depth, n.Depth); n.Children.ForEach(Measure); }
        Measure(root);
        if (depth == 0)
            return "";
        var radius = Math.Min(plot.W, plot.H) / 2;
        var (cx, cy) = (plot.X + plot.W / 2, plot.Y + plot.H / 2);
        var ring = radius / (depth + 1);
        var svg = new StringBuilder();
        var labels = new StringBuilder();
        void Draw(HierarchyNode node, double start, double sweep)
        {
            var total = node.Children.Sum(c => c.Size);
            var angle = start;
            foreach (var child in node.Children.Where(c => c.Size > 0).OrderByDescending(c => c.Size))
            {
                if (total <= 0)
                    break;
                var share = sweep * child.Size / total;
                var (inner, outer) = (ring * child.Depth, ring * (child.Depth + 1));
                svg.Append($"<path d=\"{Slice(cx, cy, outer, inner, angle, share)}\"{paint.Fill(fill(child), 0, 0, defs)}{paint.Stroke(border(child), 0, 0, defs)}/>");
                var style = child.Children.Count == 0 ? nodeStyle(child) : baseStyle;
                var lineHeight = LineHeight(style);
                var textContent = child.Children.Count == 0 ? leafLabel(child) : (showParentNames ? child.Name : null);
                var lines = new List<string>();
                if (!string.IsNullOrEmpty(textContent))
                {
                    var ok = true;
                    foreach (var segment in textContent.Split('\n'))
                    {
                        var wrapped = WrapCharacters(segment, style, ring - 1.5);
                        if (wrapped.Count == 0) { ok = false; break; }
                        lines.AddRange(wrapped);
                    }
                    if (!ok) lines.Clear();
                }
                var middleRadius = (inner + outer) / 2;
                if (lines.Count > 0 && lines.Count * lineHeight + 2 * 3.6 <= middleRadius * share * Math.PI / 180)
                {
                    var degrees = angle + share / 2;
                    var middle = degrees * Math.PI / 180;
                    var (lx, ly) = (cx + Math.Sin(middle) * middleRadius, cy - Math.Cos(middle) * middleRadius);
                    var rotation = degrees <= 180 ? degrees - 90 : degrees - 270;
                    labels.Append($"<g transform=\"translate({Px(lx)} {Px(ly)}) rotate({Units.Css(rotation)})\">");
                    var top = -lines.Count * lineHeight / 2;
                    foreach (var line in lines)
                    {
                        labels.Append(text.Label(line, style, -Width(line, style) / 2, top + Ascent(style)));
                        top += lineHeight;
                    }
                    labels.Append("</g>");
                }
                Draw(child, angle, share);
                angle += share;
            }
        }
        Draw(root, 0, 360);
        return svg.Append(labels).ToString();
    }
}
