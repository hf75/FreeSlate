using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The kinds of charts all versions have, as against those of 2016 (<see cref="ChartExModel"/>): their trend lines drawn on, single points,
/// legends' keys, nets of radars and lines between bars (measured in Excel with tests/corpus/xlsx/print/k-lines, k-points, k-fills and
/// k-parts, and two pages of nine charts each; Word and PowerPoint draw charts by the same rules).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>Whether the chart is of such a kind.</summary>
    bool Classic => ex == null;

    /// <summary>Whether a legend has lines and others: the keys of bars are then as wide as those of the lines, and signs alone stand in their middle (measured: 19.2 x 4.94 pt).</summary>
    bool KeysBesideLines(List<LegendEntry> entries) => Classic && entries.Any(e => e.LineKey) && entries.Any(e => !e.LineKey && !e.Circle);

    /// <summary>Whether the values of a group, or its x, stand on an axis of powers.</summary>
    bool OnPowers(ChartGroup group, bool alongX) =>
        model.Axes.Any(a => a.IsValue && a.LogBase is > 1 && group.AxisIds.Contains(a.Id) && (!group.IsScatter || a.Horizontal == alongX));

    /// <summary>Points whose x are texts, if only one of them is, stand at 1, 2, 3 and so on; their labels say the texts (measured).</summary>
    void PlaceTexts()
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
    IEnumerable<(double Min, double Max)> WholeRanges(ChartGroup group, ChartAxis axis)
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
    /// How far a trend line is drawn beyond its points: on an axis whose points stand on its marks whole categories alone
    /// (measured: one and a half further ends at one).
    /// </summary>
    double Periods(ChartGroup group, XElement line, string way)
    {
        var periods = ChartModel.Number(line, way) ?? 0;
        if (Classic && !group.IsScatter)
            periods = Math.Clamp(periods, -MostPeriods, MostPeriods);
        return Classic && !group.IsScatter && model.Axes.Any(a => a.IsValue && group.AxisIds.Contains(a.Id) && a.CrossBetween == "midCat") ? Math.Floor(periods) : periods;
    }

    /// <summary>
    /// How many empty categories stand before the first and behind the last, so that the trend lines end above the axis
    /// (measured: two for a line drawn two further; half a category further, where the axis has half a one beside its points,
    /// none).
    /// </summary>
    (int Lead, int Ahead) EmptyPeriods(AxisLayout layout)
    {
        if (!Classic || layout.Categories == 0)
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
    static double CrossingAt(AxisLayout category) => category.Lead > 1 ? category.Boundary(-1) : category.Start;

    /// <summary>The line a point of a line gives the segment that ends at it; null for that of its series.</summary>
    XElement? SegmentLine(ChartSeries series, int point) =>
        Classic && point >= 0 && series.Points.TryGetValue(point, out var dPt) ? dPt.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") : null;

    /// <summary>The marker of a point: its own, which takes what it does not say from that of its series; null for none.</summary>
    XElement? PointMarker(ChartSeries series, int point, XElement? usual)
    {
        if (!Classic || !series.Points.TryGetValue(point, out var dPt) || dPt.Element(Ns.C + "marker") is not { } own || own.Element(Ns.C + "symbol") == null && usual == null)
            return usual;
        if (ChartModel.Val(own, "symbol") == "none")
            return null;
        var marker = new XElement(own);
        marker.Add(usual?.Elements().Where(piece => own.Element(piece.Name) == null).Select(piece => new XElement(piece)));
        return marker;
    }

    /// <summary>The name of the slice of a second pie's points, in the language of the workbook (measured: "Andere").</summary>
    string? RestName(ChartSeries series, int point) =>
        Classic && point >= series.Values.Count && groupOf.TryGetValue(series, out var group) && group.Type == "ofPieChart" ? culture.TwoLetterISOLanguageName == "de" ? "Andere" : "Other" : null;

    /// <summary>How far from its middle the names around a net stand, for each point of its radius (measured: 1.0403 to 1.042, in PowerPoint and Word alike).</summary>
    const double NetReach = 1.041;

    /// <summary>The room above and below a net for names of so many lines.</summary>
    static double NetMargin(TextStyle style, int lines) => LabelHeight(style, lines) + Ascent(style) / 3 - 5.3;

    /// <summary>The last line of a name cut short: as many of its words as leave room for "…", of a single word as many letters.</summary>
    static string ShortLine(string last, TextStyle style, double room)
    {
        while (Width(last + "…", style) > room && last.LastIndexOf(' ') is > 0 and var space)
            last = last[..space];
        return ExcelCut(last, style, room) + "…";
    }

    /// <summary>
    /// The names around a net in their lines, and its radius. A name is at most a quarter as wide as the plot area, broken
    /// between its words, a longer word between its letters, and has as many lines as three quarters of the way to the next
    /// one hold, the last of them with "…" where more would follow. The net leaves room for the widest line at its sides, but
    /// above and below for one only; for more where names with that room would not fit side by side into nine tenths of
    /// the way between two of them, unless that made the net less than half as large as the plot area (measured with names of
    /// one to twelve words around nets of 4, 5, 8 and 12 points, letters of 9, 10 and 14 pt and three sizes of charts: 84 nets
    /// to a tenth of a point, but for four of the longest names).
    /// </summary>
    (List<List<string>> Names, double Radius) NetNames(List<string> labels, TextStyle style, Box outer)
    {
        var next = 2 * Math.PI / Math.Max(3, labels.Count);
        double Beside(double wide) => outer.W / 2 - wide - Ascent(style) / 3 + 3.13;
        double Below(int lines) => outer.H / 2 - NetMargin(style, lines);
        var room = Math.Max(1, outer.W / 4);
        var least = Math.Max(1, outer.H / 4 + 2.15);
        var high = Math.Max(least, Below(1));
        if (labels.Max(l => Rows(l, 0.88 * next * high)) is > 1 and var rows && Below(rows) >= least)
            high = Below(rows);
        var whole = labels.Select(l => ExcelLines(l, style, room)).ToList();
        var most = Math.Max(1, (int)LabelRows(style, 0.74 * next * Math.Min(high, Beside(Widest(whole)))));
        var shown = whole.Select(l => l.Count <= most ? l : [.. l.Take(most - 1), ShortLine(l[most - 1], style, room)]).ToList();
        return (shown, Math.Max(1, Math.Min(high, Beside(Widest(whole.Select(l => l.Count <= most ? l : [.. l.Take(most - 1)]))))));

        double Widest(IEnumerable<IEnumerable<string>> names) => names.SelectMany(l => l).Select(l => Width(l, style)).DefaultIfEmpty(0).Max();

        // The lines of a name that is broken between its words only.
        int Rows(string name, double wide)
        {
            var (count, at) = (1, "");
            foreach (var word in name.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                if (at.Length > 0 && Width(at + " " + word, style) > wide)
                    (count, at) = (count + 1, word);
                else
                    at = at.Length > 0 ? at + " " + word : word;
            }
            return count;
        }
    }

    /// <summary>
    /// A name beside its corner of a net: its lines in the middle of the widest, that beside its place at the net's sides,
    /// above it at the top and below it at the bottom. "…" is not counted for the middle, and a line above the chart is left
    /// out (measured).
    /// </summary>
    string NetName(List<string> lines, TextStyle style, (double X, double Y) at, double sin, double cos)
    {
        double Counted(string l) => Width(l.TrimEnd('…'), style);
        var (line, wide) = (LineStep(style), lines.Max(Counted));
        var center = Math.Abs(sin) < 1e-6 ? at.X : sin > 0 ? at.X + wide / 2 : at.X - wide / 2;
        var first = Math.Abs(sin) >= 1e-6 ? CenteredBaseline(style, at.Y) - (lines.Count - 1) * line / 2
            : cos > 0 ? at.Y - 2 * LabelRise(style) - Descent(style) - (lines.Count - 1) * line
            : at.Y + Ascent(style);
        return string.Concat(lines.Select((l, i) => first + i * line < 0 ? "" : Written(l, style, center - Counted(l) / 2, first + i * line)));
    }

    /// <summary>
    /// The lines between the bars of a stacked chart (c:serLines): for each series from where its part of a bar ends to where
    /// it ends in the next that has one, from edge to edge (measured: a blank is passed over, a negative part ends below).
    /// </summary>
    string SeriesLines(ChartGroup group, XElement lines, AxisLayout category, AxisLayout value)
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
                    svg.Append(Part(group.Series[k], i, Mark(ChartPartKind.SeriesLines, group.Horizontal
                        ? Polyline([(start, from), (end, to)], outline, closed: false)
                        : Polyline([(from, start), (to, end)], outline, closed: false), PlaceOf(group))));
                }
                before = i;
            }
        }
        return svg.ToString();
    }

    /// <summary>
    /// What is drawn in the plot area of a chart without flat axes, over the area's fill and under its outline: a chart in
    /// space fills its whole room, its axes' labels included, whose ends the outline covers; that of a pie lies under the slices
    /// (measured: xlsx/print/c-outlines; PowerPoint and Word draw both, too).
    /// </summary>
    string Grounded(string drawn, Box plot, bool over = true)
    {
        string Ground(bool filled, bool lined) => Area(model.PlotArea?.Element(Ns.C + "spPr"), plot, snap: false, filled: filled, lined: lined);
        return Mark(ChartPartKind.PlotArea, Ground(true, !over) + (flatPlot is { } inner ? Body(inner) : ""), plot) + drawn + (over ? Ground(false, true) : "");
    }
}
