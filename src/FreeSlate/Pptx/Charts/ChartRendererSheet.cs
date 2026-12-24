using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The kinds of charts all versions have, on a sheet of a workbook: what Excel's pages show of them that PowerPoint and Word
/// were not asked about, whose charts stay as they are (measured with tests/corpus/xlsx/print/k-lines, k-points, k-fills and
/// k-parts, and two pages of nine charts each).
/// </summary>
public sealed partial class ChartRenderer
{
    bool OnSheet => ex == null && slide.Presentation.Excel;

    /// <summary>A bar chart whose categories run down from the top: its series stand in the legend in their order.</summary>
    bool SheetUpright(ChartGroup group) => OnSheet && model.Axes.Any(a => !a.IsValue && a.Reversed && group.AxisIds.Contains(a.Id));

    /// <summary>Whether a legend has lines and bars: the keys of the bars are then as wide as those of the lines (measured: 19.2 x 4.94 pt).</summary>
    bool SheetKeys(List<LegendEntry> entries) => OnSheet && entries.Any(e => e.LineKey) && entries.Any(e => !e.LineKey && !e.MarkerOnly && !e.Circle);

    /// <summary>Whether the values of a group, or its x, stand on an axis of powers.</summary>
    bool SheetPowers(ChartGroup group, bool alongX) =>
        model.Axes.Any(a => a.IsValue && a.LogBase is > 1 && group.AxisIds.Contains(a.Id) && (!group.IsScatter || a.Horizontal == alongX));

    /// <summary>Points whose x are texts, if only one of them is, stand at 1, 2, 3 and so on; their labels say the texts (measured).</summary>
    void SheetPlaces()
    {
        foreach (var series in model.Groups.Where(g => g.IsScatter).SelectMany(g => g.Series))
        {
            if (series.Element.Element(Ns.C + "xVal")?.Elements().FirstOrDefault()?.Name.LocalName is not ("strRef" or "strLit" or "multiLvlStrRef"))
                continue;
            series.XValues.Clear();
            series.XValues.AddRange(Enumerable.Range(1, series.Values.Count).Select(i => (double?)i));
        }
    }

    /// <summary>
    /// The ranges an axis of values counts: those of all charts, the ends of the trend lines drawn further than their points
    /// (measured: x up to 6 and a line ten further, axes to 20 and, for its end at 157, to 180), and on an axis of powers what
    /// is above zero alone (measured: an error bar down to 0.5 beside one below zero, an axis of base 2 from 0.5 on).
    /// </summary>
    IEnumerable<(double Min, double Max)> SheetRanges(ChartGroup group, ChartAxis axis)
    {
        var ranges = Ranges(group, axis).ToList();
        // The scale holds the trend lines, too (measured: xlsx/print/k-powers).
        foreach (var (from, to, trend) in Trends(group))
        {
            if (group.IsScatter && axis.Horizontal)
                ranges.Add((from, to));
            else if (trend.At is { } at)
                ranges.AddRange(new[] { at(from), at(to) }.OfType<double>().Where(double.IsFinite).Select(v => (v, v)));
        }
        if (axis.LogBase is not > 1)
            return ranges;
        var numbers = group.Stacked ? [] : group.Series.SelectMany(s => group.IsScatter && axis.Horizontal ? s.XValues : s.Values).OfType<double>();
        return ranges.SelectMany(r => new[] { r.Min, r.Max }).Concat(numbers).Where(v => v > 0).Select(v => (v, v));
    }

    /// <summary>The trend lines, and from where to where they are drawn.</summary>
    IEnumerable<(double From, double To, Trend Trend)> Trends(ChartGroup group)
    {
        foreach (var series in group.Series)
        {
            foreach (var line in series.Element.Elements(Ns.C + "trendline").Where(l => ChartModel.Val(l, "trendlineType") != "movingAvg"))
            {
                var (back, on) = (Math.Max(0, Periods(group, line, "backward")), Math.Max(0, Periods(group, line, "forward")));
                if (DataPoints(group, series) is { Count: > 1 } data && Fit(line, data, _ => "") is { } trend)
                    yield return (data.Min(p => p.X) - back, data.Max(p => p.X) + on, trend);
            }
        }
    }

    /// <summary>The most empty categories drawn beside the points: a file may say any number of periods. A limit of Excel's was not looked for.</summary>
    const int MostPeriods = 4096;

    /// <summary>
    /// How far a trend line is drawn beyond its points: on a sheet's axis whose points stand on its marks whole categories alone
    /// (measured: one and a half further ends at one).
    /// </summary>
    double Periods(ChartGroup group, XElement line, string way)
    {
        var periods = ChartModel.Number(line, way) ?? 0;
        if (OnSheet && !group.IsScatter)
            periods = Math.Clamp(periods, -MostPeriods, MostPeriods);
        return OnSheet && !group.IsScatter && model.Axes.Any(a => a.IsValue && group.AxisIds.Contains(a.Id) && a.CrossBetween == "midCat") ? Math.Floor(periods) : periods;
    }

    /// <summary>
    /// How many empty categories stand before the first and behind the last, so that the trend lines end above the axis
    /// (measured: two for a line drawn two further; half a category further, where the axis has half a one beside its points,
    /// none).
    /// </summary>
    (int Lead, int Ahead) SheetPeriods(AxisLayout layout)
    {
        if (!OnSheet || layout.Categories == 0)
            return (0, 0);
        double first = 1, last = layout.Categories;
        foreach (var (from, to, _) in layout.Groups.SelectMany(Trends))
            (first, last) = (Math.Min(first, from), Math.Max(last, to));
        int Whole(double beyond) => (int)Math.Clamp(Math.Ceiling(beyond - (layout.Between ? 0.5 : 0) - 1e-9), 0, MostPeriods);
        return (Whole(1 - first), Whole(last - layout.Categories));
    }

    /// <summary>
    /// Where the axis of values crosses that of the categories: at its beginning, but where a trend line is drawn back two
    /// categories or more, before the last of the empty ones (measured: its labels stand there, inside the plot).
    /// </summary>
    static double SheetCrossing(AxisLayout category) => category.Lead > 1 ? category.Boundary(-1) : category.Start;

    /// <summary>
    /// How far a label stands from its point: half a marker further than from the end of a bar, whether the marker shows or not
    /// (measured with markers of 5 and 10 pt and without).
    /// </summary>
    double SheetLabelOffset(ChartSeries series, int point) => !OnSheet ? LabelOffset
        : LabelOffset + Math.Clamp((series.Points.TryGetValue(point, out var dPt) ? ChartModel.Number(dPt.Element(Ns.C + "marker"), "size") : null) ?? ChartModel.Number(series.Element.Element(Ns.C + "marker"), "size") ?? 5, 2, 72) / 2;

    /// <summary>
    /// The least length of an interval of a horizontal axis in font sizes (measured with bars of 9 pt letters: six intervals
    /// from 202 to 206 pt on, ten from 338 to 342, 33.8 to 34.3 pt each, whatever the numbers' width; letters of 10 pt keep six
    /// in 236 pt, those of 11 do not. Word and PowerPoint keep 36 pt).
    /// </summary>
    const double SheetInterval = 3.78;

    /// <summary>
    /// The entries of a legend at the side: a key and its name take at most a third of the chart, a longer name is broken into
    /// lines, and then every entry takes the height of the highest, its first line at the top; the legend itself is at most
    /// 3 pt wider than the third (measured in charts 258 and 387 pt wide: names up to 74.3 and 116.9 pt stay in one line, from
    /// 75.1 and 121 pt on they do not, so that a tenth of a line stays free beside them).
    /// </summary>
    (double Width, double Height) SheetSideLegend(LegendLayout layout, List<double> widths, Func<LegendEntry, double> key, double usual)
    {
        var most = width / 3;
        var line = LineHeight(layout.Style);
        var room = most - 0.1 * line;
        var names = layout.Entries.Select((e, i) => widths[i] <= room ? [e.Text] : WrapWords(e.Text, layout.Style, Math.Max(1, room - 2 * key(e)))).ToList();
        var slot = names.Max(lines => Math.Max(1, lines.Count)) * line + LegendRowPadding;
        for (var i = 0; i < names.Count; i++)
            layout.Placed.Add((names[i].Count > 1 ? layout.Entries[i] with { Lines = names[i] } : layout.Entries[i], VerticalLegendPadding, slot * i + (LegendRowPadding + line) / 2));
        if (widths.Max() > room)
            usual = names.Select((lines, i) => 2 * key(layout.Entries[i]) + lines.Max(l => Width(l, layout.Style))).Max() + 2 * VerticalLegendPadding + VerticalLegendExtra;
        return (Math.Min(usual, most + VerticalLegendExtra), slot * names.Count);
    }

    /// <summary>
    /// The labels of months and years: every one, every second and so on, as many as have room for a line of letters; flat where a label has its width, aslant from the width a slanted line takes on,
    /// else upright (measured: xlsx/print/k-dates: where a month has 9.1 pt every second one stands aslant, where it has 3.7 pt every fourth and with 1.8 pt every seventh upright).
    /// </summary>
    void FitMonths(AxisLayout layout, double slot)
    {
        var line = LineHeight(layout.Style);
        var skip = Math.Max(1, (int)Math.Ceiling(line / Math.Max(1e-6, slot) - 1e-9));
        layout.DateSkip = skip;
        layout.Rotation = slot * skip >= layout.MaxLabelWidth + layout.Style.Size ? 0 : slot * skip >= Math.Sqrt(2) * line ? -45 : -90;
    }

    /// <summary>
    /// The height of a legend at the side: one with more entries than fit is as tall as the lines with room for them, and shows the entries that begin in it
    /// (measured: xlsx/print/k-dates, 8 of 12 and of 20 names in 162 pt, 7 beneath a title; k-powers, 4 of 14 that take three lines each).
    /// </summary>
    static double SheetCut(LegendLayout layout, double needed, double room, double row)
    {
        if (needed <= room)
            return needed;
        var height = Math.Max(1, Math.Floor(room / row + 1e-6)) * row;
        layout.Placed.RemoveAll(p => p.RowCenter - row / 2 > height - 1e-6);
        return height;
    }

    /// <summary>A number at an axis. In sheets the general format goes over to powers of ten from 1E+09 on (measured: xlsx/print/k-dates; labels at points write 1700000000).</summary>
    string AxisNumber(double value, string format) =>
        OnSheet && Math.Abs(value) >= 1e9 && format.Equals("General", StringComparison.OrdinalIgnoreCase) ? value.ToString("0.#####E+00", culture) : NumberFormat.Format(value, format, culture);

    /// <summary>The names with those of the empty categories: none, but on an axis of dates the dates that follow.</summary>
    List<string> SheetNames(AxisLayout layout, List<string> names, int count, int ahead)
    {
        var unit = layout.Groups.Select(g => g.TimeUnit).FirstOrDefault(u => u != null);
        var date = unit != null && names.Count >= count && double.TryParse(names[count - 1], NumberStyles.Float, CultureInfo.InvariantCulture, out var last) && last is > 0 and < 2900000 ? DateTime.FromOADate(last) : (DateTime?)null;
        string Next(int k) => date is not { } day ? "" : (unit switch { "months" => day.AddMonths(k), "years" => day.AddYears(k), _ => day.AddDays(k) }).ToOADate().ToString(CultureInfo.InvariantCulture);
        return [.. Enumerable.Range(0, count).Select(i => i < names.Count ? names[i] : (i + 1).ToString(culture)), .. Enumerable.Range(1, ahead).Select(Next)];
    }

    /// <summary>The line a point of a line gives the segment that ends at it; null for that of its series.</summary>
    XElement? SegmentLine(ChartSeries series, int point) =>
        OnSheet && point >= 0 && series.Points.TryGetValue(point, out var dPt) ? dPt.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") : null;

    /// <summary>The marker of a point: its own, which takes what it does not say from that of its series; null for none.</summary>
    XElement? PointMarker(ChartSeries series, int point, XElement? usual)
    {
        if (!OnSheet || !series.Points.TryGetValue(point, out var dPt) || dPt.Element(Ns.C + "marker") is not { } own || own.Element(Ns.C + "symbol") == null && usual == null)
            return usual;
        if (ChartModel.Val(own, "symbol") == "none")
            return null;
        var marker = new XElement(own);
        marker.Add(usual?.Elements().Where(piece => own.Element(piece.Name) == null).Select(piece => new XElement(piece)));
        return marker;
    }

    /// <summary>The name of the slice of a second pie's points, in the language of the workbook (measured: "Andere").</summary>
    string? SheetRest(ChartSeries series, int point) =>
        OnSheet && point >= series.Values.Count && groupOf.TryGetValue(series, out var group) && group.Type == "ofPieChart" ? culture.TwoLetterISOLanguageName == "de" ? "Andere" : "Other" : null;

    /// <summary>
    /// The lines between the bars of a stacked chart (c:serLines): for each series from where its part of a bar ends to where
    /// it ends in the next that has one, from edge to edge (measured: a blank is passed over, a negative part ends below).
    /// </summary>
    string SheetSeriesLines(ChartGroup group, XElement lines, AxisLayout category, AxisLayout value)
    {
        var outline = lines.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } ln
            ? OutlineReader.Merge([(ln, colors)])
            : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");
        if (outline is not { Visible: true })
            return "";
        var ends = new double?[group.Series.Count, category.Categories];
        for (var i = 0; i < category.Categories; i++)
        {
            double positive = 0, negative = 0;
            var total = group.PercentStacked ? group.Series.Sum(s => Math.Abs(s.Values.ElementAtOrDefault(i) ?? 0)) : 1;
            for (var k = 0; k < group.Series.Count; k++)
            {
                if (group.Series[k].Values.ElementAtOrDefault(i) is not { } raw)
                    continue;
                var v = raw / (total == 0 ? 1 : total);
                ends[k, i] = value.Map(Math.Clamp(v >= 0 ? positive += v : negative += v, value.Scale.Min, value.Scale.Max));
            }
        }
        var wide = Math.Abs(category.End - category.Start) / Math.Max(1, category.Slots);
        var gap = wide * (1 - 1 / (1 + group.GapWidth / 100)) / 2 * Math.Sign(category.End - category.Start);
        var svg = new StringBuilder();
        for (var k = 0; k < group.Series.Count; k++)
        {
            var before = -1;
            for (var i = 0; i < category.Categories; i++)
            {
                if (ends[k, i] is not { } end)
                    continue;
                if (before >= 0 && ends[k, before] is { } start)
                {
                    var (from, to) = (category.Boundary(before + 1) - gap, category.Boundary(i) + gap);
                    svg.Append(ShapePart(group.Series[k], i, group.Horizontal
                        ? Polyline([(start, from), (end, to)], outline, closed: false)
                        : Polyline([(from, start), (to, end)], outline, closed: false)));
                }
                before = i;
            }
        }
        return svg.ToString();
    }
}
