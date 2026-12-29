using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The charts of Office 2016 as Excel draws them on its sheets (PresentationContext.Excel): what stands where and which
/// letters they have, measured on the pages Excel printed of some 170 charts made for it, 257.76 x 174.24 pt and larger, with
/// letters of 7 to 20 pt. PowerPoint's and Word's keep the measures ChartRendererEx has for them, although the three seem
/// to share one engine (PowerPoint's own pictures show names cut and staggered the same way).
/// </summary>
public sealed partial class ChartRenderer
{
    bool Excel => ex != null && slide.Presentation.Excel;

    // The title's line begins 5.45 pt below the chart's edge; the room of the plot and its labels ends 6.54 pt before the
    // edges (6.48 at the top without a title), 4.82 pt below the title's line, 10.34 pt below a legend above it, 10.39 pt
    // above one below and 13.58 pt beside one. A Pareto chart keeps 6.48 pt more at both sides.
    const double ExcelTitleTop = 5.45, ExcelMargin = 6.54, ExcelTop = 6.48, ExcelTitleGap = 4.82, ExcelLegendGapAbove = 10.34,
        ExcelLegendGapBelow = 10.39, ExcelLegendGapBeside = 13.58, ExcelParetoMargin = 6.48;

    // Labels stand 6.48 pt from the plot whatever their size; numbers and the axes' titles reach 1.13 pt over the room's edge,
    // names 1 pt over its lower one, and a text counts for a hundredth more than its letters take (measured: names of 4.73,
    // 28.34, 68.36 and 77.2 pt have 4.74, 28.62, 69.06 and 77.94 pt).
    const double ExcelLabelGap = 6.48, ExcelNumberBleed = 1.13, ExcelNameBleed = 1.0, ExcelTextRest = 1.01;

    // The keys of a legend as in Word; an entry is 10.8 pt and its text wide, 7.2 pt lie between two, in a row as in columns
    // as wide as the widest, and a row holds what 14.4 pt less than nine tenths of the chart's width hold (measured: of
    // 257.76 pt 217.35 fit and 217.66 do not, of 193.32 pt 158.55 and 160.43, of 386.64 pt 332.49 and 340.25, of 773.28 pt
    // 680.5 and 711.4); the row stands 1.74 pt right of the middle, keys on the left 3.44 pt further in.
    const double ExcelEntry = 10.8, ExcelEntryGap = 7.2, ExcelLegendShare = 0.9, ExcelLegendRest = 14.4, ExcelLegendShift = 1.74, ExcelLeftKeys = 3.44;

    /// <summary>A name beside an axis as it is shown.</summary>
    /// <param name="Lines">What is written: one line, or all the lines of a name that may run over.</param>
    /// <param name="Width">How wide the name counts where it is put in its place: without the "…" that hangs over.</param>
    /// <param name="Cut">Whether it ends in "…".</param>
    sealed record ExcelName(List<string> Lines, double Width, bool Cut);

    /// <summary>The names of an axis, and the length each may have.</summary>
    readonly Dictionary<AxisLayout, (List<ExcelName> Names, double Room)> excelNames = [];

    // ---------------------------------------------------------------- letters

    /// <summary>
    /// The look of a text's letters: of one written out its run's, over the paragraph's where the run does not say; of one the
    /// chart makes up (numbers, names, "Chart Title") the paragraph's end (measured: a size in a:defRPr alone changes only a
    /// title written out).
    /// </summary>
    static XElement? ExcelLetters(XElement? txPr)
    {
        var paragraph = txPr?.Element(Ns.A + "p");
        if (paragraph?.Element(Ns.A + "r") is not { } run)
            return paragraph?.Element(Ns.A + "endParaRPr");
        var usual = paragraph.Element(Ns.A + "pPr")?.Element(Ns.A + "defRPr");
        if (run.Element(Ns.A + "rPr") is not { } own)
            return usual;
        if (usual == null)
            return own;
        var both = new XElement(usual);
        foreach (var attribute in own.Attributes())
            both.SetAttributeValue(attribute.Name, attribute.Value);
        foreach (var piece in own.Elements())
        {
            both.Elements(piece.Name).Remove();
            if (piece.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal))
                both.Elements().Where(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal)).Remove();
            both.AddFirst(new XElement(piece));
        }
        return both;
    }

    /// <summary>
    /// The words of a title: its text's, once its letters are set those of their run, and none where they have none (measured:
    /// the title keeps its room, but nothing stands there; the same for a text of several looks, cx:rich).
    /// </summary>
    static string ExcelWords(XElement title, string made)
    {
        if (title.Element(Cx + "tx")?.Element(Cx + "rich") != null)
            return " ";
        if (title.Element(Cx + "txPr") is not { } letters)
            return title.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v")?.Value ?? made;
        var words = string.Join(" ", letters.Elements(Ns.A + "p").Select(p => string.Concat(p.Elements(Ns.A + "r").Select(r => r.Element(Ns.A + "t")?.Value))));
        return string.IsNullOrWhiteSpace(words) ? " " : words;
    }

    /// <summary>
    /// The letters of a label on a fill: the gray that stands out from it ten to one, darker than a light fill, lighter than a
    /// dark one (measured in the luminance of WCAG 2: 2D2D2D on 00FF00, 1F1F1F on FFC000, 131313 on 92D050, FAFAFA on 404040,
    /// FEFEFE on all fills between, A5A5A5 and 00B0F0 among them). Gradients and patterns of any color count as white
    /// (measured: 424242 on them all in the styles 382, 384, 387, 398 and 425).
    /// </summary>
    static TextStyle ExcelOn(TextStyle style, Fill fill)
    {
        if (fill is NoFill)
            return style;
        var color = fill is SolidFill solid ? solid.Color : RgbColor.White;
        static double Linear(double v) => v <= 0.04045 ? v / 12.92 : Math.Pow((v + 0.055) / 1.055, 2.4);
        var ground = 0.2126 * Linear(color.R) + 0.7152 * Linear(color.G) + 0.0722 * Linear(color.B) + 0.05;
        var light = Math.Clamp(ground >= 0.5 ? ground / 10 - 0.05 : ground * 10 - 0.05, 0, 1);
        var gray = Math.Min(254 / 255.0, light <= 0.0031308 ? light * 12.92 : 1.055 * Math.Pow(light, 1 / 2.4) - 0.055);
        return style with { Color = new RgbColor(gray, gray, gray, style.Color.A) };
    }

    /// <summary>Whether a text's letters have a color of their own, which they keep on every fill (measured: red ones, and even gray 595959, on blue bars).</summary>
    static bool ExcelColored(XElement? txPr) => ExcelLetters(txPr)?.Elements().Any(e => e.Name.LocalName.EndsWith("Fill", StringComparison.Ordinal)) == true;

    /// <summary>
    /// The room around the letters of a label in points: what its own properties or those of the style part say, none where
    /// neither does (measured: the names in the cells of a treemap stand 3 pt further in and 1.5 pt higher in the styles 410
    /// and 417, whose parts say so, than in 412, 413 and 415, whose do not).
    /// </summary>
    (double Left, double Top, double Right, double Bottom) ExcelInsets(XElement? txPr)
    {
        var (own, styled) = (txPr?.Element(Ns.A + "bodyPr"), chartStyle?.Element(Ns.Cs + "dataLabel")?.Element(Ns.Cs + "bodyPr"));
        double Of(string name) => long.TryParse(own?.Str(name) ?? styled?.Str(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var emu) ? emu / Units.EmuPerPoint : 0;
        return (Of("lIns"), Of("tIns"), Of("rIns"), Of("bIns"));
    }

    /// <summary>The ground of the legend, around its entries (measured in the styles 408 and 417).</summary>
    static Box ExcelLegendGround(Box entries) => new(entries.X - 8.03, entries.Y - 4.9, entries.W + 12.78, entries.H + 9.8);

    readonly Dictionary<RgbColor, string?> shades = [];

    /// <summary>
    /// The shape of a point with the effects its style gives it in the color of its place (measured: the shadow within the
    /// patterns of 367, 382, 396, 418 and 423, under the outline of 382 and 418).
    /// </summary>
    string ExcelShaded(Fill fill, Outline? outline, RgbColor place, Func<Fill, Outline?, string> draw)
    {
        if (!Excel || chartStyle?.Element(Ns.Cs + "dataPoint")?.Element(Ns.Cs + "spPr")?.Element(Ns.A + "effectLst") is not { } said)
            return draw(fill, outline);
        if (!shades.TryGetValue(place, out var id))
            shades[place] = id = SvgEffects.Filter(said, colors.WithPlaceholder(place), width * PxPerPt, height * PxPerPt, defs);
        if (id == null)
            return draw(fill, outline);
        var apart = outline is { Visible: true } && said.Element(Ns.A + "innerShdw") != null;
        var (shape, line) = (draw(fill, apart ? null : outline), apart ? draw(Fill.None, outline) : "");
        if (together == null)
            return Shaded(id, shape, line);
        var first = !together.TryGetValue(place, out var all);
        if (first)
            together[place] = all = ($"\u0001{together.Count}\u0002", id, new StringBuilder(), new StringBuilder());
        all.Shapes.Append(shape);
        all.Lines.Append(line);
        return first ? all.Mark : "";
    }

    static string Shaded(string filter, string shapes, string lines) => $"<g filter=\"url(#{filter})\">{shapes}</g>{lines}";

    /// <summary>
    /// The bars of each color while they are drawn, and the mark that stands for them in the markup: Excel shades them as one
    /// (measured: the columns of a histogram of the style 367, which touch, have no shadow between them, and Excel's pages
    /// hold the bars of a waterfall of 396 as one picture).
    /// </summary>
    Dictionary<RgbColor, (string Mark, string Filter, StringBuilder Shapes, StringBuilder Lines)>? together;

    /// <summary>The baseline of a line of letters centered on a place.</summary>
    static double ExcelCentered(TextStyle style, double center) => center + (Ascent(style) - Descent(style)) / 2;

    /// <summary>
    /// A bar or a box: on paper with its edges where they are (measured: to the printer's 600 dots an inch), in a window on
    /// whole pixels, a bar on those that lie in it whole, so that a line of the ground shows between the columns of a
    /// histogram (measured at 100 % with a waterfall, a funnel and a histogram; the boxes of box charts are not measured
    /// there). The cells of a treemap have their edges between the pixels, too (measured at 75, 100 and 130 %).
    /// </summary>
    string ExcelBar(Box box, Fill fill, Outline? outline, bool middle = false)
    {
        var at = slide.Presentation.Screen == 0 || middle ? box : InnerPixels(box);
        Box? together = null;
        if (shaded != null && !middle && fill is GradientFill && Fill.MainColor(fill) is { } color)
        {
            together = shaded.TryGetValue(color, out var before) ? before : null;
            if (gathering)
                shaded[color] = before != null ? new Box(Math.Min(before.X, at.X), Math.Min(before.Y, at.Y), Math.Max(before.Right, at.Right) - Math.Min(before.X, at.X), Math.Max(before.Bottom, at.Bottom) - Math.Min(before.Y, at.Y)) : at;
        }
        return Rect(at, fill, outline, snap: slide.Presentation.Screen != 0, over: together);
    }

    /// <summary>The room the bars with a gradient take together, by the color of that, while they are drawn.</summary>
    Dictionary<RgbColor, Box>? shaded;

    /// <summary>Whether that room is still being gathered.</summary>
    bool gathering;

    /// <summary>
    /// Bars, whose gradients run over all of a color together, not over each (measured with waterfalls, funnels and
    /// histograms in the styles 369, 398, 399, 425 and 426: the lowest bar begins where the highest ends).
    /// </summary>
    string ExcelBars(Func<string> draw)
    {
        if (!Excel)
            return draw();
        (shaded, gathering, together) = ([], true, []);
        var before = defs.Length;
        var drawn = draw();
        gathering = false;
        if (shaded.Count > 0)
        {
            defs.Length = before;
            shades.Clear();
            effects.Clear();
            together.Clear();
            drawn = draw();
        }
        foreach (var (mark, filter, shapes, lines) in together.Values)
            drawn = drawn.Replace(mark, Shaded(filter, shapes.ToString(), lines.ToString()), StringComparison.Ordinal);
        (shaded, together) = (null, null);
        return drawn;
    }

    /// <summary>The pixels of the window that lie in a box whole, one at least.</summary>
    Box InnerPixels(Box box)
    {
        double First(double at, double origin) => (Math.Ceiling((origin + at * PxPerPt) * Dots - 1e-6) / Dots - origin) / PxPerPt;
        double Last(double at, double origin) => (Math.Floor((origin + at * PxPerPt) * Dots + 1e-6) / Dots - origin) / PxPerPt;
        var (x, y, pixel) = (First(box.X, originX), First(box.Y, originY), 1 / (Dots * PxPerPt));
        return new Box(x, y, Math.Max(pixel, Last(box.Right, originX) - x), Math.Max(pixel, Last(box.Bottom, originY) - y));
    }

    /// <summary>
    /// A column of a histogram. On paper its sides stand on whole pixels of 1/96 inch, counted from 3/8 pt before the chart's
    /// edge, those at or before their place, so that some columns are a pixel wider than others and all touch (measured with
    /// 60 columns: of 46.93 pt each they are 46.5 and 47.25 pt wide). A column of nothing is not drawn.
    /// </summary>
    string ExcelColumn(Box box, Fill fill, Outline? outline) => box.H < 0.01 ? "" : ExcelBar(ExcelColumnPlace(box), fill, outline);

    Box ExcelColumnPlace(Box box)
    {
        static double Before(double x) => Math.Floor((x + 0.375) / 0.75 + 1e-6) * 0.75 - 0.375;
        return slide.Presentation.Screen == 0 ? box with { X = Before(box.X), W = Before(box.Right) - Before(box.X) } : box;
    }

    // ---------------------------------------------------------------- layout

    /// <summary>The room of the plot with its labels.</summary>
    Box ExcelOuterPlot(TitleLayout? title, LegendLayout? legend)
    {
        double left = ExcelMargin, top = ExcelTop, right = width - ExcelMargin, bottom = height - ExcelMargin;
        if (title is { Overlay: false })
        {
            switch ((string?)ex?.Title?.Attribute("pos") ?? "t")
            {
                case "b": bottom = title.Box.Y + TitlePaddingY - ExcelTitleGap; break;
                case "l": left = title.Box.Right - TitlePaddingX + ExcelTitleGap; break;
                case "r": right = title.Box.X + TitlePaddingX - ExcelTitleGap; break;
                default: top = title.Bottom - TitlePaddingY + ExcelTitleGap; break;
            }
        }
        if (legend is { Overlay: false })
        {
            switch (legend.Position)
            {
                case "t": top = legend.Box.Bottom + ExcelLegendGapAbove; break;
                case "b": bottom = legend.Box.Y - ExcelLegendGapBelow; break;
                case "l": left = legend.Box.Right - ExcelLeftKeys + ExcelLegendGapBeside; break;
                default: right = legend.Box.X - ExcelLegendGapBeside; break;
            }
        }
        if (ex?.VisibleSeries.Any(s => s.Layout == "paretoLine") == true)
            (left, right) = (left + ExcelParetoMargin, right - ExcelParetoMargin);
        return new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    /// <summary>
    /// The plot area, the steps of its axes and the way their names fit.
    /// <para>Excel lays a chart out twice. First with the width of the whole room for the names: an axis gets the smallest
    /// steps, at most ten for the range of its numbers, that go into the height over the names, n of them into 0.983 n - 0.74
    /// lines of its letters and 6.28 pt, two into 1.86 lines. In the plot itself, which begins half a line lower and ends
    /// 5.5 pt above the names, its numbers need n - 0.5 lines and 1.2 pt, and never less than 9.25 pt; on the right they need
    /// n lines. With less it loses them all with the room they had, only its grid lines stay, and the chart is not laid out
    /// again (measured point by point in charts 78 to 190 pt high with 1, 2, 3 and 6 steps and letters of 9 and 13 pt, and
    /// with 10 steps: xlsx/print/c-numbersgone).</para>
    /// <para>Else once more with the width the numbers leave. Names that are turned or in two rows now, or take more height
    /// turned another way, can leave too little for the steps; they are then chosen anew for what there is. Numbers beside
    /// names in two rows are not shown closer than a line, but keep their room (10.84 pt are not, 11.20 pt are).</para>
    /// <para>The names stand in one row, in two, the first in the lower, or turned (see ExcelTurn). In all but one row no name
    /// counts longer than a third of the chart's height below the plot's top; in two it may be as wide as its share of the
    /// chart's width, too. Longer ones are wrapped there and show their first line with "…". Names that would reach over the
    /// edges move the plot's sides in, and where the second time turns them another way the sides keep the larger margin.</para>
    /// <para>An axis without numbers or names keeps the distance it has to them, one that is not there keeps none. A plot whose
    /// numbers are all below zero begins without the half line, that of a Pareto chart always 5.28 pt lower.</para>
    /// </summary>
    /// <param name="room">The room of the plot with its labels before the axes' titles take theirs.</param>
    /// <param name="outer">What the titles leave of it.</param>
    Box ExcelPlot(Box room, Box outer, List<AxisLayout> axes)
    {
        excelNames.Clear();
        var values = axes.Where(a => a.Axis.IsValue && !a.Axis.Horizontal).ToList();
        var names = axes.FirstOrDefault(a => !a.Axis.IsValue && a.HasLabels && a.Names.Count > 0);
        if (axes.Any(a => a is { Axis: { IsValue: false, Horizontal: false } }))
            return ExcelNamesBeside(names, room, outer, axes);

        static bool Right(AxisLayout axis) => axis.Axis.Position == "r";
        var pareto = values.FirstOrDefault(Right);
        var line = names == null ? 0 : LineHeight(names.Style);

        // What the numbers beside the plot take, or only their distance where there are none.
        var (gone, unseen) = (new HashSet<AxisLayout>(), new HashSet<AxisLayout>());
        double Beside(AxisLayout axis) => !axis.Visible ? (Right(axis) ? ExcelLabelGap - ExcelNumberBleed - ExcelParetoMargin : 0)
            : (axis.HasLabels && !gone.Contains(axis) ? axis.MaxLabelWidth * ExcelTextRest : 0) + ExcelLabelGap - ExcelNumberBleed
              + (axis.HasLabels && UnitLabel(axis.Axis) is { } unit ? LineHeight(unit.Style) + UnitLabelColumn : 0);
        double Side(bool right) => values.Where(v => Right(v) == right).Select(Beside).DefaultIfEmpty(0).Max();
        // Numbers reach half a line above the plot.
        double Head(bool any = false) => Math.Max(pareto == null ? 0 : LineHeight(pareto.Style) / 2 - 0.21,
            values.Where(v => v.HasLabels && (any || !gone.Contains(v) && v.Scale.Max > 0)).Select(v => LineHeight(v.Style) / 2 - 1.07).DefaultIfEmpty(0).Max());

        var (head, bottom) = (0.0, outer.Bottom);
        double Apart(AxisLayout axis) => !axis.HasLabels ? double.PositiveInfinity : (bottom - outer.Y - head) / Math.Max(1, axis.Labels.Count - 1);
        // The height so many numbers over the lowest take in the plot.
        double Taken(AxisLayout axis, int steps, double right) => Right(axis) ? right * LineHeight(axis.Style) * steps
            : Math.Max(9.25, (1.0075 * steps - 0.5) * LineHeight(axis.Style) + 1.22);
        bool Fits(AxisLayout axis, double right) => !axis.HasLabels || bottom - outer.Y - head >= Taken(axis, Math.Max(1, axis.Labels.Count - 1), right);
        // The smallest steps that go into the height.
        void Divide(AxisLayout axis, double high, Func<int, double> taken)
        {
            for (var most = 10; most > 0; most--)
            {
                ScaleValueAxis(axis, most, interval: 1);
                if (!axis.HasLabels || high >= taken(axis.Labels.Count - 1))
                    return;
            }
        }
        void First(double taken, double foot)
        {
            foreach (var axis in values)
                Divide(axis, outer.H - taken, steps => Math.Max(1.862 * LineHeight(axis.Style), (0.983 * steps - 0.74) * LineHeight(axis.Style) + 6.28));
            head = Head();
            bottom = outer.Bottom - foot;
            gone.UnionWith(values.Where(v => !Fits(v, 1)));
            head = Head();
        }

        // Where the plot has to begin and to end for the names to stay on the chart.
        var (from, to) = (room.X, double.PositiveInfinity);
        if (names == null)
        {
            First(0, axes.Any(a => !a.Axis.IsValue && a.Visible) ? ExcelLabelGap - ExcelNumberBleed : 0);
            // The lowest number stays on the chart.
            bottom = Math.Min(bottom, outer.Bottom + ExcelNameBleed - values.Where(v => v.HasLabels && !gone.Contains(v)).Select(v => LineHeight(v.Style) / 2).DefaultIfEmpty(0).Max());
        }
        else
        {
            var count = Math.Max(1, names.Categories);
            var longest = Math.Max(line, (height - room.Y - Head(true)) / 3);
            var share = (room.W + 2 * ExcelNumberBleed) / count;
            var widths = names.Names.Select(n => Width(n, names.Style)).ToList();
            var widest = widths.Max();
            var pair = widths.Zip(widths.Skip(1), (a, b) => (a + b) / 2).DefaultIfEmpty(0).Max();
            var cuts = ExcelCuts(names.Axis.TxPr);
            for (var pass = 0; pass == 0 || pass == 1 && gone.Count == 0; pass++)
            {
                var slot = Math.Max(0.1, (pass == 0 ? room.W : Math.Min(room.Right - Side(true), to) - Math.Max(room.X + Side(false), from)) / count);
                (names.ExMode, names.Rotation) = ExcelTurn(widest, pair, longest, line, slot);
                var allowed = names.ExMode switch { ExLabelMode.Straight => slot, ExLabelMode.Staggered => Math.Max(longest, share), _ => longest };
                var fitted = names.Names.Select(n => ExcelNameOf(n, names.Style, allowed, cuts)).ToList();
                excelNames[names] = (fitted, allowed);
                double Long(ExcelName name) => name.Cut || name.Lines.Count > 1 ? allowed : name.Width * ExcelTextRest;
                var a = -names.Rotation * Math.PI / 180;
                var taken = names.ExMode switch
                {
                    ExLabelMode.Straight => line,
                    ExLabelMode.Staggered => 2 * line,
                    _ => fitted.Max(Long) * Math.Sin(a) + line * Math.Cos(a),
                };
                for (var i = 0; i < fitted.Count && names.ExMode != ExLabelMode.Straight; i++)
                {
                    var length = Long(fitted[i]);
                    if (names.ExMode == ExLabelMode.Staggered)
                    {
                        from = Math.Max(from, room.X - ExcelNumberBleed + length / 2 - slot * (i + 0.5));
                        to = Math.Min(to, room.Right + 1.07 - length / 2 + slot * (count - i - 0.5));
                    }
                    else
                        from = Math.Max(from, room.X - ExcelNumberBleed + length * Math.Cos(a) + line / 2 * Math.Sin(a) - slot * (i + 0.5));
                }
                if (pass == 0)
                {
                    First(taken, taken + ExcelLabelGap - ExcelNameBleed);
                    continue;
                }
                bottom = outer.Bottom - taken - ExcelLabelGap + ExcelNameBleed;
                foreach (var axis in values.Where(v => !Fits(v, 0.953)))
                    Divide(axis, bottom - outer.Y - head, steps => Taken(axis, steps, 0.953));
                if (names.ExMode != ExLabelMode.Straight)
                    unseen.UnionWith(values.Where(v => Apart(v) < LineHeight(v.Style)));
            }
        }

        var left = Math.Max(room.X + Side(false), from) + outer.X - room.X;
        var right = Math.Min(room.Right - Side(true), to) + outer.Right - room.Right;
        foreach (var axis in gone.Union(unseen))
            axis.Labels = [];
        return new Box(left, outer.Y + head, Math.Max(1, right - left), Math.Max(1, bottom - outer.Y - head));
    }

    /// <summary>
    /// How names stand below their axis: in one row while the widest and 1.1 pt go into a category's width (measured: one of
    /// 37.14 pt among shorter ones stands in 38.30 pt, one of 18.29 pt does not in 19.18 pt) and neighbors keep 1.5 pt between
    /// them (equal ones of 17.37 pt do in 19.18 pt, of 17.91 pt do not); in two up to 1.3 times that width (1.284 stand in two,
    /// 1.309 do not); else turned by the first of 30 and 60 degrees at which the longest is at most 1.6 times as wide as a
    /// category (1.595 stand at 30 degrees, 1.608 at 60; 1.559 at 60, 1.631 at 90), and upright where neither will do.
    /// </summary>
    static (ExLabelMode Mode, double Rotation) ExcelTurn(double widest, double pair, double longest, double line, double slot)
    {
        if (widest + 1.1 <= slot && pair + 1.5 <= slot)
            return (ExLabelMode.Straight, 0);
        var length = Math.Min(widest * ExcelTextRest, longest);
        if (length <= 1.3 * slot)
            return (ExLabelMode.Staggered, 0);
        foreach (var degrees in (ReadOnlySpan<int>)[30, 60])
        {
            var (sin, cos) = Math.SinCos(degrees * Math.PI / 180);
            if (length * cos + line * sin <= 1.6 * slot)
                return (ExLabelMode.Rotated, -degrees);
        }
        return (ExLabelMode.Rotated, -90);
    }

    /// <summary>
    /// The plot of a funnel, whose names stand on its left: a third of the chart's width at most, longer ones cut after their
    /// first line, however high their bar is. Without names their distance stays, without the axis the bars reach 0.75 pt over
    /// the plot's room.
    /// </summary>
    Box ExcelNamesBeside(AxisLayout? names, Box room, Box outer, List<AxisLayout> axes)
    {
        foreach (var axis in axes.Where(a => a.Axis.IsValue))
            ScaleValueAxis(axis, axis.Axis.Horizontal ? room.W : room.H);
        var widest = 0.0;
        if (names != null)
        {
            var third = (room.W + 2 * ExcelNumberBleed) / 3;
            var fitted = names.Names.Select(n => ExcelNameOf(n, names.Style, third, ExcelCuts(names.Axis.TxPr))).ToList();
            widest = fitted.Max(n => n.Cut || n.Lines.Count > 1 ? third : n.Width * ExcelTextRest);
            excelNames[names] = (fitted, widest);
        }
        if (axes.All(a => a.Axis.IsValue || !a.Visible))
            return new Box(outer.X - 0.75, outer.Y - 0.75, outer.W + 1.5, outer.H + 1.5);
        var left = outer.X - ExcelNumberBleed + widest + ExcelLabelGap;
        return new Box(left, outer.Y, Math.Max(1, outer.Right - left), outer.H);
    }

    /// <summary>
    /// Whether names that do not fit are cut: always, but not where the axis has letters of its own in a box that lets them run
    /// over (measured: the names then go on in lines of their own, over each other and past the chart's edge).
    /// </summary>
    static bool ExcelCuts(XElement? txPr) => txPr == null || (string?)txPr.Element(Ns.A + "bodyPr")?.Attribute("vertOverflow") is "ellipsis" or "clip";

    /// <summary>
    /// A name in the length it may have: whole, or wrapped there, between words and long words between letters; of the lines only
    /// the first is shown, with "…" and as many letters less as that takes.
    /// </summary>
    static ExcelName ExcelNameOf(string name, TextStyle style, double room, bool cuts)
    {
        name = name.ReplaceLineEndings(" ");
        var whole = Width(name, style);
        if (whole * ExcelTextRest <= room + 0.01)
            return new([name], whole, false);
        var lines = ExcelLines(name, style, room);
        if (!cuts)
            return new(lines, lines.Max(l => Width(l, style)), false);
        var line = ExcelCut(lines[0], style, room + 0.1);
        return new([line + "…"], Width(line, style), true);
    }

    /// <summary>The lines of a text at most as wide as the room, but at least one letter each.</summary>
    static List<string> ExcelLines(string text, TextStyle style, double room)
    {
        if (text.Length == 0)
            return [text];
        var letter = text.Distinct().Max(c => Width(c.ToString(), style));
        var lines = WrapCharacters(text, style, Math.Max(room, letter + 0.01));
        return lines.Count == 0 ? [text] : lines;
    }

    /// <summary>A line without as many of its last letters as it takes for "…" to go into the room after it: one stays at least.</summary>
    static string ExcelCut(string line, TextStyle style, double room)
    {
        var (low, high) = (1, line.Length);
        while (low < high)
        {
            var middle = (low + high + 1) / 2;
            if (Width(line[..middle].TrimEnd() + "…", style) <= room)
                low = middle;
            else
                high = middle - 1;
        }
        if (low < line.Length && low > 1 && char.IsHighSurrogate(line[low - 1]))
            low--;
        return line[..Math.Min(low, line.Length)].TrimEnd();
    }

    /// <summary>
    /// The labels of an axis: numbers beside the plot and names on its left end 6.5 pt before it, their line centered on their
    /// place (of a name that runs over its first, the others below it); names below the plot are centered on their category,
    /// cut ones without their "…"; turned ones end at the middle of their category with the highest corner of their line
    /// 6.5 pt below the plot, cut ones centered in the length they may have.
    /// </summary>
    string ExcelAxisLabels(AxisLayout layout, Box plot)
    {
        var svg = new StringBuilder();
        var style = layout.Style;
        var line = LineHeight(style);
        if (layout.Axis.IsValue)
        {
            var places = layout.Scale.Ticks().Select(layout.Map).ToList();
            for (var i = 0; i < layout.Labels.Count && i < places.Count; i++)
            {
                var own = i < layout.LabelColors.Count && layout.LabelColors[i] is { } color ? style with { Color = color } : style;
                var label = layout.Labels[i];
                var x = layout.Axis.Horizontal ? places[i] - Width(label, own) / 2 : layout.Axis.Position == "r" ? plot.Right + ExcelLabelGap : plot.X - ExcelLabelGap - Width(label, own) * ExcelTextRest;
                svg.Append(Written(label, own, x, layout.Axis.Horizontal ? plot.Bottom + ExcelLabelGap + Ascent(own) : ExcelCentered(own, places[i])));
            }
            if (!layout.Axis.Horizontal && layout.Labels.Count > 0)
                svg.Append(ExUnitLabel(layout, layout.Axis.Position == "r" ? plot.Right : plot.X));
            return svg.ToString();
        }
        if (!excelNames.TryGetValue(layout, out var fitted))
            return "";
        for (var i = 0; i < fitted.Names.Count && i < layout.Categories; i++)
        {
            var name = fitted.Names[i];
            var place = layout.Center(i);
            var several = name.Lines.Count > 1;
            if (!layout.Axis.Horizontal)
            {
                var y = ExcelCentered(style, place);
                foreach (var part in name.Lines)
                {
                    var wide = name.Cut ? name.Width : Width(part, style);
                    svg.Append(Written(part, style, name.Cut || several ? plot.X - ExcelLabelGap - fitted.Room / 2 - wide / 2 : plot.X - ExcelLabelGap - wide - 0.15, y));
                    y += line;
                }
                continue;
            }
            var top = plot.Bottom + ExcelLabelGap;
            if (layout.ExMode == ExLabelMode.Rotated)
            {
                var a = -layout.Rotation * Math.PI / 180;
                svg.Append($"<g transform=\"translate({Px(place)} {Px(top + line / 2 * Math.Cos(a))}) rotate({Units.Css(layout.Rotation)})\">");
                var y = ExcelCentered(style, 0);
                foreach (var part in name.Lines)
                {
                    var wide = name.Cut ? name.Width : Width(part, style);
                    svg.Append(Written(part, style, name.Cut || several ? -fitted.Room / 2 - wide / 2 : -wide - 0.3, y));
                    y += line;
                }
                svg.Append("</g>");
                continue;
            }
            var baseline = top + (layout.ExMode == ExLabelMode.Staggered && i % 2 == 0 ? line : 0) + Ascent(style);
            foreach (var part in name.Lines)
            {
                svg.Append(Written(part, style, place - (name.Cut ? name.Width : Width(part, style)) / 2, baseline));
                baseline += line;
            }
        }
        return svg.ToString();
    }

    // ---------------------------------------------------------------- labels of bars

    /// <summary>
    /// A label at a bar: outside its line stands on the bar's end, inside it hangs at the end or stands on the base, without
    /// any gap; it is moved in where it would pass the plot (see ExcelWithin), and where more than half of it then lies on the
    /// bar it takes letters that stand out from the bar (see ExcelOn), wherever it is said to stand.
    /// </summary>
    /// <param name="falling">Whether the bar grows downwards.</param>
    string ExcelBarLabel(ExDataLabelInfo label, Box bar, bool falling, Fill fill, Box plot)
    {
        var lines = label.Text.Split('\n');
        var (wide, high) = (lines.Max(l => Width(l, label.Style)), lines.Length * LineHeight(label.Style));
        var letters = wide;
        (wide, high) = (wide + label.Insets.Left + label.Insets.Right, high + label.Insets.Top + label.Insets.Bottom);
        var y = label.Pos switch
        {
            "ctr" => (bar.Y + bar.Bottom - high) / 2,
            "inEnd" => falling ? bar.Bottom - high : bar.Y,
            "inBase" => falling ? bar.Y : bar.Bottom - high,
            _ => falling ? bar.Bottom : bar.Y - high,
        };
        (var x, y) = ExcelWithin(plot, bar.X + (bar.W - wide) / 2, y, wide, high);
        var covered = Math.Max(0, Math.Min(bar.Right, x + wide) - Math.Max(bar.X, x)) * Math.Max(0, Math.Min(bar.Bottom, y + high) - Math.Max(bar.Y, y));
        return ExcelLabel(lines, covered > wide * high / 2 && !label.Colored ? ExcelOn(label.Style, fill) : label.Style, label.SpPr, x, y, letters, label.Insets);
    }

    /// <summary>
    /// The place of a label that stays with the plot: it may pass it by 1.14 pt above, 1.08 pt below, 0.85 pt on the left and
    /// 1.07 pt on the right.
    /// </summary>
    static (double X, double Y) ExcelWithin(Box plot, double x, double y, double wide, double high) =>
        (Math.Max(plot.X - 0.85, Math.Min(plot.Right + 1.07 - wide, x)), Math.Max(plot.Y - 1.14, Math.Min(plot.Bottom + 1.08 - high, y)));

    /// <summary>The box of a label, which is as large as its lines (measured: 9.24 x 11.04 pt for "60" in letters of 9 pt).</summary>
    string ExcelLabelBox(XElement? look, Box box) =>
        look != null && (FillReader.FindFill(look) != null || look.Element(Ns.A + "ln") != null) ? Area(new XElement(Ns.C + "spPr", look.Elements()), box, snap: false) : "";

    /// <summary>The lines of a label, centered in their width, on its box, which is as much larger as its insets say.</summary>
    string ExcelLabel(IReadOnlyList<string> lines, TextStyle style, XElement? look, double x, double y, double wide, (double Left, double Top, double Right, double Bottom) insets = default)
    {
        var svg = new StringBuilder(ExcelLabelBox(look, new Box(x, y, wide * ExcelTextRest + insets.Left + insets.Right, lines.Count * LineHeight(style) + insets.Top + insets.Bottom)));
        (x, y) = (x + insets.Left, y + insets.Top);
        foreach (var line in lines)
        {
            svg.Append(Written(line, style, x + (wide - Width(line, style)) / 2, y + Ascent(style)));
            y += LineHeight(style);
        }
        return svg.ToString();
    }

    /// <summary>
    /// The labels of a histogram's or a Pareto chart's columns, which are its points as they stand, the largest of a Pareto
    /// chart first. The name of a column with a range of numbers is its number (measured: "1, 12" for the first with twelve
    /// values).
    /// </summary>
    string ExcelColumnLabels(ExSeries series, List<AxisLayout> axes, Box plot, List<string> categories, List<double?> counts, double gap, string format, bool ranges)
    {
        if (series.Element.Element(Cx + "dataLabels") is not { } labels || axes.FirstOrDefault(a => !a.Axis.IsValue) is not { } category || axes.FirstOrDefault(a => a.Axis.IsValue) is not { } value)
            return "";
        var svg = new StringBuilder();
        var group = model.Groups.First(g => g.IsBar);
        var wide = Math.Abs(category.Boundary(1) - category.Boundary(0)) / (1 + gap);
        var ground = Math.Clamp(0, value.Scale.Min, value.Scale.Max);
        for (var i = 0; i < counts.Count; i++)
        {
            if (counts[i] is not { } count
                || ResolveExDataLabel(labels, i, series.Name, ranges ? (i + 1).ToString(CultureInfo.InvariantCulture) : categories[i], count, format, "outEnd", defaultShowValue: true, defaultShowCategory: false, displayUnit: DisplayUnit(value.Axis)) is not { } label)
                continue;
            var (y0, y1) = (value.Map(ground), value.Map(count));
            var bar = ExcelColumnPlace(new Box(category.Center(i) - wide / 2, Math.Min(y0, y1), wide, Math.Abs(y1 - y0)));
            // A column of nothing counts as one that grows down.
            svg.Append(ExcelBarLabel(label, bar, count <= 0, ExPointFill(group, group.Series[0], series, i, i), plot));
        }
        return svg.ToString();
    }

    /// <summary>
    /// Which of a box's values have a dot: its outliers and, where they are shown, the points inside, without one at each end of
    /// its whiskers. From the lowest up a dot that would lie over the last one is left out, and its label with it (measured with
    /// xlsx/print/c-boxdots: 2.96 pt from middle to middle are too near for dots of 3 pt, 3.02 pt are not).
    /// </summary>
    static List<int> ExcelBoxDots(BoxStats box, bool outliers, bool inside, AxisLayout value, double dot)
    {
        var (low, high) = (box.All.IndexOf(box.LowWhisker), box.All.LastIndexOf(box.HighWhisker));
        var last = double.NaN;
        var shown = new List<int>();
        for (var i = 0; i < box.All.Count; i++)
        {
            if (i == low || i == high || !(i > low && i < high ? inside : outliers) || Math.Abs(value.Map(box.All[i]) - last) < dot)
                continue;
            last = value.Map(box.All[i]);
            shown.Add(i);
        }
        return shown;
    }

    /// <summary>
    /// The labels of a box: every one of its numbers has one, whole, and so have the points that have dots; they
    /// begin at the right end of what they name, or end at its left one, over each other where the numbers are close. The
    /// points of a box chart are the values of each box from the least on, whether they are shown or not, then its lower
    /// quartile, its median, the upper quartile and the mean (measured with labels of as many colors).
    /// </summary>
    /// <param name="first">How many points the boxes before this one have.</param>
    /// <param name="dots">Which of its values have dots.</param>
    /// <param name="cap">Half the width of the whiskers' ends.</param>
    string ExcelBoxLabels(ExSeries series, int first, string name, BoxStats box, bool mean, List<int> dots, string format, AxisLayout value, Box plot, double center, double half, double cap)
    {
        var svg = new StringBuilder();
        var labels = series.Element.Element(Cx + "dataLabels");
        var all = box.All;
        void One(int index, double number, double reach)
        {
            if (ResolveExDataLabel(labels, first + index, series.Name, name, number, format, "r", defaultShowValue: true, defaultShowCategory: false, displayUnit: DisplayUnit(value.Axis)) is not { } label)
                return;
            var letters = Width(label.Text, label.Style);
            var (wide, high) = (letters + label.Insets.Left + label.Insets.Right, LineHeight(label.Style) + label.Insets.Top + label.Insets.Bottom);
            var (x, y) = ExcelWithin(plot, label.Pos switch { "l" => center - reach - wide, "r" => center + reach, _ => center - wide / 2 }, value.Map(number) - high / 2, wide, high);
            svg.Append(ExcelLabel([label.Text], label.Style, label.SpPr, x, y, letters, label.Insets));
        }
        if (labels == null)
            return "";
        One(all.IndexOf(box.LowWhisker), box.LowWhisker, cap);
        if (box.HighWhisker != box.LowWhisker)
            One(all.LastIndexOf(box.HighWhisker), box.HighWhisker, cap);
        One(all.Count, box.Q1, half);
        One(all.Count + 1, box.Median, half);
        One(all.Count + 2, box.Q3, half);
        if (mean)
            One(all.Count + 3, box.Mean, 3.5);
        foreach (var dot in dots)
            One(dot, all[dot], 1.5);
        return svg.ToString();
    }

    /// <summary>
    /// The lines of a box: its color at 80 %, that of its place among the series also where another is given to it, unless
    /// its style has another line or leaves the box empty (measured: 407 and 409 in the color itself, 372 in black).
    /// </summary>
    Outline ExcelBoxLine(int index)
    {
        var color = AutoColor(index);
        if (StyledOutline("dataPoint", color) is { Visible: true } styled && (styled.Fill is not SolidFill line || line.Color != color || StyledFill("dataPoint", color) is NoFill))
            return styled;
        return new Outline(9525, new SolidFill(new RgbColor(color.R * 0.8, color.G * 0.8, color.B * 0.8, color.A)), "solid", "flat", "miter", 8, "sng");
    }

    // ---------------------------------------------------------------- treemaps and sunbursts

    /// <summary>The label of a part of a treemap or a sunburst.</summary>
    /// <param name="Colored">Whether its letters have a color of their own.</param>
    /// <param name="Look">The look of its box.</param>
    /// <param name="Insets">The room around its letters.</param>
    sealed record ExcelPartLabel(string Text, TextStyle Style, bool Colored, XElement? Look, (double Left, double Top, double Right, double Bottom) Insets);

    /// <summary>How the parts of a treemap or a sunburst look.</summary>
    /// <param name="Banner">The fill of a branch's banner; null for the usual gray.</param>
    /// <param name="Dressed">Whether a part has a look, of its own or of the branch it belongs to: those stand over the others with their lines.</param>
    /// <param name="Place">The color of the place of its branch.</param>
    /// <param name="Reach">How far the parts reach over the plot's room: 0.75 pt; a line said for any of them takes half its width of that, which goes for the first 0.42 pt.</param>
    sealed record ExcelParts(Func<HierarchyNode, Fill> Fill, Func<HierarchyNode, Fill?> Banner, Func<HierarchyNode, Outline> Border, Func<HierarchyNode, bool> Dressed, Func<HierarchyNode, ExcelPartLabel?> Label, Func<HierarchyNode, RgbColor> Place, double Reach);

    /// <summary>
    /// The branches of names in several columns: a cell without a name stands for the one above it, a name begins its branch
    /// anew, and a level left out in between is passed over. A row that names only an outer level gives its value to that
    /// branch itself, which a sunburst counts beside those of its children and a treemap leaves out. Without any names every
    /// value is a branch, called by its number.
    /// </summary>
    static HierarchyNode ExcelHierarchy(ExData data, bool sunburst)
    {
        var root = new HierarchyNode { Name = "", Depth = 0 };
        var levels = data.Levels.AsEnumerable().Reverse().ToList();
        var above = new string?[levels.Count];
        for (var i = 0; i < data.Count; i++)
        {
            for (var level = 0; level < levels.Count; level++)
            {
                if ((i < levels[level].Count ? levels[level][i] : null) is not { Length: > 0 } name)
                    continue;
                above[level] = name;
                Array.Clear(above, level + 1, levels.Count - level - 1);
            }
            var path = above.Where(name => name != null).ToList();
            if (path.Count == 0)
                path.Add((i + 1).ToString(CultureInfo.InvariantCulture));
            var node = root;
            for (var d = 0; d < path.Count; d++)
            {
                var last = d == path.Count - 1;
                var child = node.Children.LastOrDefault(c => c.Name == path[d] && (!last || c.Children.Count > 0 && c.Point < 0));
                if (child == null)
                    node.Children.Add(child = new HierarchyNode { Name = path[d]!, Depth = d + 1 });
                node = child;
            }
            node.Point = i;
            node.Own = Math.Max(0, data.Values.ElementAtOrDefault(i) ?? 0);
        }
        // Points are the parts of all levels, each before those in it: 1 the first branch, 2 its first part.
        var number = -1;
        void Count(HierarchyNode node, HierarchyNode? above)
        {
            (node.Number, node.Above) = (number++, above);
            node.Children.ForEach(c => Count(c, node));
        }
        Count(root, null);
        double Sum(HierarchyNode node) => node.Size = node.Children.Count == 0 ? node.Own : node.Children.Sum(Sum) + (sunburst ? node.Own : 0);
        Sum(root);
        for (var branch = 0; branch < root.Children.Count; branch++)
            Mark(root.Children[branch], branch);
        return root;

        static void Mark(HierarchyNode node, int branch)
        {
            node.Branch = branch;
            node.Children.ForEach(c => Mark(c, branch));
        }
    }

    /// <summary>
    /// The cells of a branch: the largest first in rows, at the left of the space left as a column where it is at least as wide
    /// as high, else along its top. Another cell joins the row while that does not make the worst cell worse, by how far its
    /// width over its height is from one (measured on 38 treemaps; the ratio of the longer side to the shorter one, which
    /// this way of cutting is known by, gives other rows).
    /// </summary>
    static List<(HierarchyNode Node, Box Box)> ExcelCells(List<HierarchyNode> children, Box box)
    {
        var made = new List<(HierarchyNode, Box)>();
        var total = children.Sum(c => c.Size);
        if (total <= 0 || box.W <= 0 || box.H <= 0)
            return made;
        var scale = box.W * box.H / total;
        var left = box;
        for (var first = 0; first < children.Count;)
        {
            var column = left.W >= left.H;
            var side = column ? left.H : left.W;
            if (side <= 0)
                break;
            double Worst(double area, double smallest, double largest)
            {
                var deep = area / side;
                double Off(double cell) => Math.Abs((column ? deep * deep / cell : cell / (deep * deep)) - 1);
                return Math.Max(Off(smallest), Off(largest));
            }
            var (count, area, largest) = (1, children[first].Size * scale, children[first].Size * scale);
            var worst = Worst(area, largest, largest);
            while (first + count < children.Count)
            {
                var next = children[first + count].Size * scale;
                var with = Worst(area + next, next, largest);
                if (with > worst)
                    break;
                (count, area, worst) = (count + 1, area + next, with);
            }
            var thick = area / side;
            var at = column ? left.Y : left.X;
            for (var i = first; i < first + count; i++)
            {
                var length = children[i].Size * scale / thick;
                made.Add((children[i], column ? new Box(left.X, at, thick, length) : new Box(at, left.Y, length, thick)));
                at += length;
            }
            left = column ? new Box(left.X + thick, left.Y, Math.Max(0, left.W - thick), left.H) : new Box(left.X, left.Y + thick, left.W, Math.Max(0, left.H - thick));
            first += count;
        }
        return made;
    }

    /// <summary>
    /// A treemap. The names stand 3.75 pt inside their cells, a cell's at its lower left, a branch's at the upper left of all
    /// its cells or in a banner above them, gray unless the branch or the series has a color of its own, 18.72 pt high however
    /// large its letters are, which is left out where there is no room for it. A name is wrapped in the cell's width; as many
    /// lines as leave 7.5 pt of its height are shown, but one wherever it fits, the last with "…" where more would follow, and
    /// those of a name whose lines leave less stand in the middle of the height. With letters of its own in a box that lets
    /// them run over (see ExcelCuts) the lines go down from 3.75 pt below the cell's top, as many as its height holds.
    /// </summary>
    string ExcelTreemap(HierarchyNode root, Box plot, ExcelParts parts, bool cuts, string parentLabels)
    {
        var svg = new StringBuilder();
        var dressed = new StringBuilder();
        var names = new StringBuilder();
        void Cell(HierarchyNode node, Box box, Fill fill) => (parts.Dressed(node) ? dressed : svg).Append(ExcelShaded(fill, parts.Border(node), parts.Place(node), (f, o) => Rect(box, f, o, snap: false)));
        void Lay(HierarchyNode node, Box box)
        {
            if (node.Children.Count == 0)
            {
                Cell(node, box, parts.Fill(node));
                Name(parts.Label(node), box, true);
                return;
            }
            // Only the outermost branches are named.
            if (node.Depth == 1 && parentLabels != "none")
            {
                const double high = 18.72;
                if (parentLabels != "banner")
                    Name(parts.Label(node), box, false);
                else if (box.H >= high)
                {
                    var gray = new SolidFill(colors.Resolve(new XElement(Ns.A + "schemeClr", new XAttribute("val", "bg1"), new XElement(Ns.A + "lumMod", new XAttribute("val", "65000")))));
                    Cell(node, box with { H = high }, parts.Banner(node) ?? gray);
                    Name(parts.Label(node), box with { H = high }, false);
                    box = box with { Y = box.Y + high, H = box.H - high };
                }
            }
            foreach (var (child, cell) in ExcelCells(node.Children.Where(c => c.Size > 0).OrderByDescending(c => c.Size).ToList(), box))
                Lay(child, cell);
        }
        void Name(ExcelPartLabel? label, Box box, bool below)
        {
            if (label == null || string.IsNullOrWhiteSpace(label.Text) || box.H < LineHeight(label.Style))
                return;
            var style = label.Style;
            var line = LineHeight(style);
            var (roomLeft, roomTop, roomRight, roomBottom) = label.Insets;
            var room = box.W - 7.3 - roomLeft - roomRight;
            var lines = label.Text.Split('\n').SelectMany(part => ExcelLines(part.Length == 0 ? " " : part, style, room)).ToList();
            var most = Math.Max(1, (int)Math.Min(1000, Math.Floor((cuts ? box.H - 7.5 - roomTop - roomBottom : box.H) / line + 1e-6)));
            var fits = lines.Count * line + 7.5 + roomTop + roomBottom <= box.H;
            if (lines.Count > most)
            {
                lines = [.. lines.Take(most - 1), cuts ? ExcelCut(lines[most - 1], style, room) + "…" : lines[most - 1]];
            }
            var high = lines.Count * line;
            var y = fits && below ? box.Bottom - 3.75 - roomBottom - high : fits || !cuts ? box.Y + 3.75 + roomTop : box.Y + (box.H - high) / 2;
            // Lines stand in the middle of the widest; one letter with its "…" may reach over the room, but begins with it.
            var wide = Math.Min(room, lines.Max(l => Width(l, style)));
            names.Append(ExcelLabelBox(label.Look, new Box(box.X + 3.75, y - roomTop, wide * ExcelTextRest + roomLeft + roomRight, high + roomTop + roomBottom)));
            foreach (var part in lines)
            {
                names.Append(Written(part, style, box.X + 3.75 + roomLeft + Math.Max(0, wide - Width(part, style)) / 2, y + Ascent(style)));
                y += line;
            }
        }
        Lay(root, new Box(plot.X - parts.Reach, plot.Y - parts.Reach, plot.W + 2 * parts.Reach, plot.H + 2 * parts.Reach));
        return svg.Append(dressed).Append(names).ToString();
    }

    /// <summary>
    /// A sunburst: the rings as wide as the hole, the branches clockwise from the top, the largest first and of equal ones the
    /// last first; a branch with a value of its own begins with it, without a part in the next ring. The names run along the
    /// ray through the middle of their part in letters that stand out from it (see ExcelOn), wrapped in the ring's width, and
    /// are left out where the part is not half as high again there as their lines (measured across the ray for one to four
    /// lines: 16.6 pt for one of 10.99 pt, 12.9 to 13.0 pt for one of 8.55 pt, 22.1 to 22.3 pt for one of 14.65 pt; the room
    /// a style keeps above and below them counts as they do).
    /// </summary>
    string ExcelSunburst(HierarchyNode root, Box plot, ExcelParts parts)
    {
        static int Depth(HierarchyNode node) => node.Children.Count == 0 ? node.Depth : node.Children.Max(Depth);
        var depth = Depth(root);
        if (depth == 0)
            return "";
        var (cx, cy) = (plot.X + plot.W / 2, plot.Y + plot.H / 2);
        var ring = (Math.Min(plot.W, plot.H) + 2 * parts.Reach) / 2 / (depth + 1);
        var svg = new StringBuilder();
        var dressed = new StringBuilder();
        var names = new StringBuilder();
        void Draw(HierarchyNode node, double start, double sweep)
        {
            if (node.Size <= 0)
                return;
            var angle = start + sweep * node.Own / node.Size;
            foreach (var child in node.Children.Where(c => c.Size > 0).OrderBy(c => c.Size).Reverse())
            {
                var share = sweep * child.Size / node.Size;
                var (inner, outer) = (ring * child.Depth, ring * (child.Depth + 1));
                var (ground, at) = (parts.Fill(child), angle);
                (parts.Dressed(child) ? dressed : svg).Append(ExcelShaded(ground, parts.Border(child), parts.Place(child), (f, o) => SlicePath(f, o, cx, cy, outer, inner, at, share)));
                if (parts.Label(child) is { } label && !string.IsNullOrWhiteSpace(label.Text))
                {
                    var style = label.Colored ? label.Style : ExcelOn(label.Style, ground);
                    var lines = label.Text.Split('\n').SelectMany(part => ExcelLines(part.Length == 0 ? " " : part, style, ring - 0.75 - label.Insets.Left - label.Insets.Right)).ToList();
                    var (middle, high, around) = ((inner + outer) / 2, lines.Count * LineHeight(style), label.Insets.Top + label.Insets.Bottom);
                    if (share >= 180 || 1.5 * (ExcelTextRest * high + around) <= 2 * middle * Math.Tan(share * Math.PI / 360))
                    {
                        var degrees = angle + share / 2;
                        var radians = degrees * Math.PI / 180;
                        var wide = lines.Max(l => Width(l, style));
                        names.Append($"<g transform=\"translate({Px(cx + Math.Sin(radians) * middle)} {Px(cy - Math.Cos(radians) * middle)}) rotate({Units.Css(degrees <= 180 ? degrees - 90 : degrees - 270)})\">")
                            .Append(ExcelLabel(lines, style, label.Look, -(wide + label.Insets.Left + label.Insets.Right) / 2, -(high + around) / 2, wide, label.Insets)).Append("</g>");
                    }
                }
                Draw(child, angle, share);
                angle += share;
            }
        }
        Draw(root, 0, 360);
        return svg.Append(dressed).Append(names).ToString();
    }
}
