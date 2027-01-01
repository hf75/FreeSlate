using System.Text;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

// The parts of a chart marked in what is drawn of it, for those who ask what lies at a place (Xlsx.ChartLayout). Drawings that are shown go without the marks.
sealed partial class ChartRenderer
{
    /// <summary>Whether each part is drawn in a group that says what it is, and whether the places of texts and of boxes that show nothing are told, too.</summary>
    internal bool Marked { get; init; }

    /// <summary>What is drawn of a part, in a group that says which one it is where one asks for that.</summary>
    /// <param name="of">The id of the axis, the place of the group or of the series among all.</param>
    /// <param name="number">Which one of these: the entry of the legend, the trend line of the series.</param>
    string Mark(ChartPartKind kind, string markup, int of = -1, int number = -1) =>
        Marked && markup.Length > 0 ? $"<g data-part=\"{(int)kind}\" data-of=\"{of}\" data-number=\"{number}\">{markup}</g>" : markup;

    /// <summary>The same for a part that is there also where nothing is drawn of it.</summary>
    string Mark(ChartPartKind kind, string markup, Box box, int of = -1, int number = -1) => Marked ? Mark(kind, Zone(box) + markup, of, number) : markup;

    /// <summary>A box that counts as filled, though nobody sees it.</summary>
    string Zone(Box box) => Marked ? $"<rect class=\"zone\" x=\"{Px(box.X)}\" y=\"{Px(box.Y)}\" width=\"{Px(Math.Max(0, box.W))}\" height=\"{Px(Math.Max(0, box.H))}\"/>" : "";

    /// <summary>The box a part is told to have where that is another one than what is drawn of it: the plot area with the labels of its axes, a label without its key.</summary>
    string Body(Box box) => Marked ? $"<rect class=\"body\" x=\"{Px(box.X)}\" y=\"{Px(box.Y)}\" width=\"{Px(Math.Max(0, box.W))}\" height=\"{Px(Math.Max(0, box.H))}\"/>" : "";

    /// <summary>A line of letters from a place on its baseline.</summary>
    string Written(string value, TextStyle style, double x, double baseline) =>
        text.Label(value, style, x, OnScreen(baseline, Ascent(style))) is { Length: > 0 } drawn ? Zone(new Box(x, baseline - Ascent(style), Width(value, style), LineHeight(style))) + drawn : "";

    /// <summary>A line that is there to be found, though nobody sees it.</summary>
    string ZoneLine((double X, double Y) from, (double X, double Y) to) => ZonePath($"M{Px(from.X)} {Px(from.Y)}L{Px(to.X)} {Px(to.Y)}");

    /// <summary>The same for an outline.</summary>
    string ZonePath(string outline) => Marked ? $"<path class=\"zone\" d=\"{outline}\"/>" : "";

    static ChartPartKind Lines(bool minor) => minor ? ChartPartKind.MinorGridlines : ChartPartKind.MajorGridlines;

    /// <summary>The entry of a legend or its key, which may stand for a point.</summary>
    string Mark(ChartPartKind kind, LegendEntry entry, int place, string markup, Box? box = null)
    {
        var (series, point) = entry.Of;
        return !Marked || markup.Length == 0 && box == null ? markup
            : $"<g data-part=\"{(int)kind}\" data-of=\"{series}\" data-number=\"{place}\" data-point=\"{point}\" data-trend=\"{entry.Trend}\">{(box is { } around ? Zone(around) : "")}{markup}</g>";
    }

    int PlaceOf(ChartGroup group) => model.Groups.IndexOf(group);

    /// <summary>Where a point itself stands, whatever is drawn of it: on a line, in a net; of an area from its edge down to its foot.</summary>
    string Spot(ChartSeries series, int point, (double X, double Y) at, (double X, double Y)? foot = null) =>
        Marked ? Part(series, point, $"<path class=\"spot\" d=\"M{Px(at.X)} {Px(at.Y)}L{Px((foot ?? at).X)} {Px((foot ?? at).Y)}\"/>") : "";

    string Spots(ChartSeries series, List<(double X, double Y)?> points) => Marked ? string.Concat(points.Select((p, i) => p is { } at ? Spot(series, i, at) : "")) : "";

    /// <summary>
    /// The places of a slice in the order in which Excel numbers them (XlPieSliceIndex): of its rim the end, the middle and the beginning, then half way in at the beginning, its tip, half way in
    /// at the end, and of a ring the inner edge from the beginning to the end.
    /// </summary>
    /// <param name="inner">The part of the radius the hole takes.</param>
    /// <param name="at">The place at an angle in degrees from the top and a part of the radius.</param>
    string SliceSpot(ChartSeries series, int point, double from, double sweep, double inner, Func<double, double, (double X, double Y)> at)
    {
        if (!Marked)
            return "";
        var (middle, to, half) = (from + sweep / 2, from + sweep, (1 + inner) / 2);
        List<(double X, double Y)> all = [at(to, 1), at(middle, 1), at(from, 1), at(from, half), at(0, 0), at(to, half)];
        if (inner > 0)
            all.AddRange([at(from, inner), at(middle, inner), at(to, inner)]);
        return Part(series, point, $"<path class=\"slice\" d=\"M{string.Join('L', all.Select(p => $"{Px(p.X)} {Px(p.Y)}"))}\"/>");
    }

    /// <summary>The same for a flat one.</summary>
    string SliceSpot(ChartSeries series, int point, double cx, double cy, double outer, double inner, double from, double sweep) =>
        SliceSpot(series, point, from, sweep, inner / outer, (angle, way) => (cx + Math.Sin(angle * Math.PI / 180) * way * outer, cy - Math.Cos(angle * Math.PI / 180) * way * outer));

    /// <summary>The places of the slices of the series a pie does not show: Excel tells them as if they lay in it, too, where the first series lies unless that is moved out (measured).</summary>
    /// <param name="spot">The place of a point's slice that begins at an angle and goes so far around.</param>
    string UnseenSlices(ChartGroup group, Func<ChartSeries, int, double, double, string> spot)
    {
        var told = new StringBuilder();
        foreach (var series in group.Series.Skip(Marked ? 1 : group.Series.Count))
        {
            var (total, angle) = (series.Values.Sum(v => Math.Abs(v ?? 0)), group.FirstSliceAngle);
            for (var i = 0; total > 0 && i < series.Values.Count; i++)
            {
                var sweep = Math.Abs(series.Values[i] ?? 0) / total * 360;
                if (group.Backwards)
                    angle -= sweep;
                told.Append(spot(series, i, angle, sweep));
                if (!group.Backwards)
                    angle += sweep;
            }
        }
        return told.ToString();
    }

    /// <summary>The places of the slices and the bars of a pie with a second plot, of all its series: the first is shown, but Excel tells those of the others as if they were (measured).</summary>
    string OfPieSpots(ChartGroup group, (double X, double Y, double R) main, (double Left, double High, bool Bar) beside)
    {
        var told = new StringBuilder();
        foreach (var series in group.Series.Take(Marked ? group.Series.Count : 0))
        {
            var values = series.Values.Select(v => Math.Abs(v ?? 0)).ToList();
            var (total, second) = (values.Sum(), SecondPlot(group, values));
            var other = second.Sum(i => values[i]);
            if (total <= 0)
                continue;
            var combined = other / total * 360;
            var (angle, below, top) = group.Backwards ? (90 - combined / 2, 0, main.Y + beside.High / 2) : (90 + combined / 2, 90 + combined / 2, main.Y - beside.High / 2);
            for (var i = 0; i < values.Count; i++)
            {
                if (!second.Contains(i))
                    told.Append(SliceSpot(series, i, main.X, main.Y, main.R, 0, Next(ref angle, values[i] / total * 360), values[i] / total * 360));
                else if (other > 0 && beside.Bar)
                    told.Append(BodySpot(series, i, new Box(beside.Left, Next(ref top, values[i] / other * beside.High), beside.High / 2, values[i] / other * beside.High)));
                else if (other > 0)
                    told.Append(SliceSpot(series, i, beside.Left + beside.High / 2, main.Y, beside.High / 2, 0, Next(ref below, values[i] / other * 360), values[i] / other * 360));
            }

            // Where a part begins, and on to the next one: forward, or back for a chart that goes against the clock.
            double Next(ref double at, double step)
            {
                var from = group.Backwards ? at - step : at;
                at = group.Backwards ? at - step : at + step;
                return from;
            }

            if (other > 0)
                told.Append(SliceSpot(series, values.Count, main.X, main.Y, main.R, 0, 90 - combined / 2, combined));
        }
        return told.ToString();
    }

    /// <summary>The room a chart in three dimensions would have within its axes if it were flat: Excel tells the places of its lines and areas by that (measured).</summary>
    Box? flatPlot;

    /// <summary>Where a point of a chart in three dimensions would stand in that room; its place and its foot are told in the measures of the box.</summary>
    string FlatSpot(ChartSeries series, int point, Frame3D frame, double x, double y, double? foot = null)
    {
        if (!Marked || flatPlot is not { } plot)
            return "";
        var across = plot.X + x / Math.Max(1e-9, frame.W) * plot.W;
        double Up(double at) => plot.Bottom - at / Math.Max(1e-9, frame.H) * plot.H;
        return Spot(series, point, (across, Up(y)), foot is { } below ? (across, Up(below)) : null);
    }

    /// <summary>The box a column or a bar fills before it is put on whole pixels.</summary>
    string BodySpot(ChartSeries series, int point, Box box) => Marked ? Part(series, point, Body(box)) : "";

    /// <summary>The box a solid body fills, of which a cone does not reach every corner.</summary>
    string BodySpot(ChartSeries series, int point, IEnumerable<(double X, double Y)> corners) => Marked && Bounds(corners) is var (x, y, w, h) ? Part(series, point, Body(new Box(x, y, w, h))) : "";
}
