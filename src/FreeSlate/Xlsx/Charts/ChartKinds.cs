using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts;

using static ChartXml;

/// <summary>A series cannot be of a kind beside those of its chart.</summary>
sealed class UncombinedKindsException(ChartKind kind) : InvalidOperationException($"Some chart types cannot be combined with other chart types: {kind}.");

/// <summary>Series that go from one kind of chart to another, and from one pair of axes to the other.</summary>
static class ChartKinds
{
    static IEnumerable<XElement> GroupsOf(Chart chart) => chart.Plot.Elements().Where(e => Groups.Contains(e.Name.LocalName));

    static List<string> AxesOf(XElement group) => [.. group.Elements(C + "axId").Select(e => (string?)e.Attribute("val") ?? "")];

    /// <summary>
    /// Where a group of series stands, noted while a chart is worked on. A file tells it by the order of the axes, and nothing of pies, which have none: columns put among pies stand on the second axes, but on the first once the
    /// workbook was opened again, and the pies on the second (measured in Excel).
    /// </summary>
    sealed record Place(bool Second);

    public static bool OnSecondAxis(Chart chart, XElement group)
    {
        var groups = GroupsOf(chart).ToList();
        if (groups.Count < 2)
            return false;
        if (groups.TrueForAll(g => g.Annotation<Place>() != null) && groups.Exists(g => !g.Annotation<Place>()!.Second))
            return group.Annotation<Place>() is { Second: true };
        var pairs = groups.Select(AxesOf).Where(a => a.Count > 0).ToList();
        if (pairs.Count == 0)
            return group != groups[0];
        var leading = AxesIn(chart).FirstOrDefault() is { } axis ? Val(axis, "axId") : null;
        var first = pairs.Find(a => a.Contains(leading ?? "")) ?? pairs[0];
        return AxesOf(group) is not [var own, ..] || !first.Contains(own);
    }

    /// <summary>
    /// The pairs of axes, that of the categories before that of the values, the first one first: that whose axis the file lists before the others'. Groups can stand crosswise to them until the file is
    /// opened again, as Excel has it when the last pie of a chart becomes columns.
    /// </summary>
    internal static List<List<string>> PairsOf(Chart chart)
    {
        var order = AxesIn(chart).Select(a => Val(a, "axId") ?? "").ToList();
        int Place(string id) => order.IndexOf(id) is >= 0 and var place ? place : int.MaxValue;
        return [.. GroupsOf(chart).Select(AxesOf).Where(a => a.Count > 1).DistinctBy(a => a[0]).OrderBy(a => Math.Min(Place(a[0]), Place(a[1])))];
    }

    /// <summary>
    /// Has all series stand on the first axes, once those or the others have lost their last. The axes keep their looks; where the last series went to the others the scales of those come along (measured).
    /// </summary>
    static void Unite(Chart chart, bool scales)
    {
        if (PairsOf(chart) is not [var first, var other, ..])
            return;
        foreach (var id in GroupsOf(chart).Elements(C + "axId").ToList())
        {
            if (other.IndexOf((string?)id.Attribute("val") ?? "") is >= 0 and < 2 and var place)
                id.SetAttributeValue("val", first[place]);
        }
        for (var i = 0; scales && i < 2; i++)
        {
            XElement? Of(string id) => AxesIn(chart).FirstOrDefault(a => Val(a, "axId") == id);
            if (Of(first[i]) is not { } to || to.Element(C + "scaling") is not { } had || Of(other[i])?.Element(C + "scaling") is not { } said)
                continue;
            if ((Val(had, "orientation") == "maxMin") != (Val(said, "orientation") == "maxMin"))
                ChartAxis.Turn(Of(first[1 - i]));
            had.ReplaceWith(new XElement(said));
        }
    }

    static IEnumerable<XElement> AxesIn(Chart chart) => chart.Plot.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal));

    /// <summary>The element a kind's series stand in.</summary>
    static string ElementOf(ChartKind kind) => ChartMarkup.Parse(ChartMarkup.Group(kind, [], "1", "2")).Name.LocalName;

    /// <summary>What series must have in common to stand in one group: nets filled and empty, points joined smoothly and straight, pies whole and drawn apart are groups of their own (measured).</summary>
    static (string, bool) SortOf(ChartKind kind) =>
        (ElementOf(kind), kind is ChartKind.RadarFilled or ChartKind.ScatterSmooth or ChartKind.ScatterSmoothMarkers or ChartKind.BarOfPie or ChartKind.PieExploded or ChartKind.DoughnutExploded);

    /// <summary>The kinds whose series can share a chart with those of others.</summary>
    static bool Combines(ChartKind kind) => kind is ChartKind.Column or ChartKind.ColumnStacked or ChartKind.ColumnPercent or >= ChartKind.Line and <= ChartKind.LineMarkersPercent
        or ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers || IsLying(kind) || IsRound(kind) || IsNet(kind);

    /// <summary>Whether a series can be of a kind beside one of another: bubbles stand among themselves, and nothing becomes prices beside others (measured).</summary>
    static bool Stands(ChartKind kind, ChartKind other) => IsBubble(kind) ? IsBubble(other) : Combines(kind) && (Combines(other) || ChartMarkup.IsStock(other));

    static bool IsLying(ChartKind kind) => kind is ChartKind.Bar or ChartKind.BarStacked or ChartKind.BarPercent;

    static bool IsBubble(ChartKind kind) => kind is ChartKind.Bubble or ChartKind.Bubble3D;

    static bool IsNet(ChartKind kind) => kind is >= ChartKind.Radar and <= ChartKind.RadarFilled;

    /// <summary>The kinds that have no axes and can stand among others.</summary>
    static bool IsRound(ChartKind kind) => kind is ChartKind.Pie or ChartKind.PieExploded or ChartKind.PieOfPie or ChartKind.BarOfPie or ChartKind.Doughnut or ChartKind.DoughnutExploded;

    /// <summary>
    /// Whether series of a kind cannot share a place with those of another (measured): pies, nets and prices stand among their own, bars apart from what has its categories beneath.
    /// </summary>
    static bool Clashes(ChartKind kind, ChartKind other)
    {
        static int Family(ChartKind kind) => IsRound(kind) ? 0 : IsNet(kind) ? 1 : ChartMarkup.IsStock(kind) ? 2 : 3;
        return Family(kind) != Family(other) || IsLying(kind) != IsLying(other);
    }

    static bool IsScatterGroup(XElement group) => group.Name.LocalName is "scatterChart" or "bubbleChart";

    /// <summary>In which order the groups stand in a file: pies, areas, columns, lines, points (measured).</summary>
    static int RankOf(XElement group) => group.Name.LocalName switch
    {
        "pieChart" or "doughnutChart" or "ofPieChart" => 0,
        "areaChart" => 1,
        "radarChart" => Val(group, "radarStyle") == "filled" ? 1 : 3,
        "barChart" => 2,
        "scatterChart" or "bubbleChart" => 4,
        _ => 3,
    };

    /// <summary>A series made anew in another kind: it keeps its name, its color where that is not the one of its place, its labels, trend lines and error bars.</summary>
    static XElement Reshape(Chart chart, ChartSeries series, ChartKind kind, int points)
    {
        var old = series.Element;
        var made = chart.Made(ChartMarkup.Series(kind, series.Source, (int)(Number(old, "order") ?? 0), points));
        if (old.Element(C + "tx") is { } name)
            Put(made, new XElement(name), Series);
        var target = ChartMarkup.Parse(ChartMarkup.Group(kind, [], "1", "2"));
        chart.HandOn(old, made, target);
        // The line that points and prices do not show stays one, as wide as it was (measured: a pie among them has no white between its slices).
        if (!chart.IsPlain && old.Element(C + "spPr")?.Element(A + "ln") is { } bare && bare.Element(A + "noFill") != null && bare.Attribute("w") is { } wide && target.Name.LocalName is not ("lineChart" or "scatterChart" or "stockChart") && kind is not (ChartKind.Radar or ChartKind.RadarMarkers))
        {
            var unseen = new XElement(A + "ln", new XAttribute("w", wide.Value), new XElement(A + "noFill"));
            foreach (var look in made.Elements(C + "dPt").Append(made).Select(p => p.Element(C + "spPr")).OfType<XElement>().Where(l => l.Element(A + "ln") != null))
                look.Element(A + "ln")!.ReplaceWith(new XElement(unseen));
            if (made.Element(C + "spPr") == null && IsRound(kind))
                Put(made, new XElement(C + "spPr", unseen), Series);
        }
        // A plain series says nothing of its color but the one it was given.
        if (chart.IsPlain && series.Color is { } own && !ChartMarkup.IsPie(kind))
        {
            var line = target.Name.LocalName is "lineChart" or "scatterChart" or "radarChart" && kind != ChartKind.RadarFilled;
            Put(made, new XElement(C + "spPr", line ? new XElement(A + "ln", ShapeColors.Fill(own)) : ShapeColors.Fill(own)), Series);
        }
        var plain = target.Name.LocalName is "barChart" or "lineChart" or "areaChart" or "scatterChart" or "bubbleChart";
        if (old.Element(C + "dLbls") is { } labels && target.Name.LocalName is not ("surfaceChart" or "surface3DChart"))
        {
            var kept = new XElement(labels);
            // A place one kind has for labels another may not have.
            if (target.Name != old.Parent!.Name)
                kept.Descendants(C + "dLblPos").Remove();
            Put(made, kept, Series);
        }
        if (plain && Val(target, "grouping") is not ("stacked" or "percentStacked"))
        {
            foreach (var line in old.Elements(C + "trendline").Reverse())
                Insert(made, new XElement(line));
        }
        if (plain)
        {
            foreach (var bars in old.Elements(C + "errBars").Reverse())
            {
                var kept = new XElement(bars);
                kept.Elements(C + "errDir").Remove();
                if (target.Name.LocalName != "barChart")
                    kept.AddFirst(new XElement(C + "errDir", new XAttribute("val", "y")));
                Insert(made, kept);
            }
        }
        return made;

        static void Insert(XElement parent, XElement child)
        {
            var rank = Array.IndexOf(Series, child.Name.LocalName);
            if (parent.Elements().LastOrDefault(e => Array.IndexOf(Series, e.Name.LocalName) is >= 0 and var at && at < rank) is { } before)
                before.AddAfterSelf(child);
            else
                parent.AddFirst(child);
        }
    }

    static int PointsOf(Chart chart, ChartSeries series) => ChartSource.Of(chart.Sheet, [series.Source]).Points;

    /// <summary>Gives a whole chart another kind.</summary>
    public static void Convert(Chart chart, ChartKind kind)
    {
        ChartMarkup.Check(kind, chart.Series.Count);
        // Series that are filtered out change with the others, and are filtered out again.
        var filtered = chart.AllSeries.Where(s => s.Filtered).ToList();
        filtered.ForEach(s => s.Filtered = false);
        Convert(chart, kind, chart.Series);
        filtered.ForEach(s => s.Filtered = true);
    }

    static void Convert(Chart chart, ChartKind kind, IReadOnlyList<ChartSeries> series)
    {
        chart.Change(() =>
        {
            var plot = chart.Plot;
            var source = ChartSource.Of(chart.Sheet, series.Select(s => s.Source));
            var made = ChartMarkup.Barely(chart.Made(ChartMarkup.PlotArea(kind, source)));
            // The sign at the last price is that of the kind, in any style.
            foreach (var sign in made.Descendants(C + "marker").Where(m => ChartMarkup.IsStock(kind) && Val(m, "symbol") == "dot"))
            {
                if (sign.Annotation<Looks.FreshLooks>() is { } fresh)
                    (fresh.Symbol, fresh.Size) = (Looks.FreshLooks.Own, Looks.FreshLooks.Own);
            }
            // Each series in the shape of the new kind, where the new plot area has one for it.
            var places = made.Descendants(C + "ser").ToList();
            for (var i = 0; i < places.Count; i++)
            {
                // The volume of a stock chart is columns, whatever the rest is.
                var shape = KindOf(places[i].Parent!) is var own && ChartMarkup.IsStock(kind) && own == ChartKind.Column ? own : kind;
                if (!ChartMarkup.IsStock(kind))
                    places[i].ReplaceWith(Reshape(chart, series[i], shape, source.Points));
                else
                    chart.HandOn(series[i].Element, places[i], places[i].Parent!);
            }
            KeepAxes(chart, made, kind);
            KeepSettings(chart, made);
            var leaning = GroupsOf(chart).Any(g => g.Name.LocalName == "pie3DChart");
            var (round, angle) = (GroupsOf(chart).Any(g => g.Name.LocalName is "pieChart" or "doughnutChart" or "ofPieChart"), GroupsOf(chart).Select(g => Val(g, "firstSliceAng")).FirstOrDefault(a => a != null) ?? "0");
            var above = GroupsOf(chart).Any(g => g.Name.LocalName == "surfaceChart");
            plot.Elements().Where(e => Groups.Contains(e.Name.LocalName) || e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).Remove();
            var pieces = made.Elements().Where(e => e.Name.LocalName is not ("layout" or "spPr")).ToList();
            // Out of the new plot area first: what has a parent is copied, without what is noted of its looks.
            pieces.Remove();
            if (plot.Element(C + "layout") is { } layout)
                layout.AddAfterSelf(pieces);
            else
                plot.AddFirst(pieces);
            // The view belongs to charts in three dimensions, which keep theirs among themselves.
            var body = plot.Parent!;
            string[] names = ["view3D", "floor", "sideWall", "backWall"];
            var had = names.Select(n => body.Element(C + n)).OfType<XElement>().ToDictionary(e => e.Name);
            foreach (var side in had.Values)
                side.Remove();
            if (ChartMarkup.View(kind) is { Length: > 0 } view)
            {
                var sides = ChartMarkup.Barely(XElement.Parse($"<r xmlns:c=\"{ChartMarkup.C}\" xmlns:a=\"{ChartMarkup.A}\">{view}</r>"));
                if (chart.IsPlain)
                    ChartMarkup.Plainly(sides);
                above |= kind is ChartKind.Contour or ChartKind.ContourWireframe;
                var pie = kind is ChartKind.Pie3D or ChartKind.Pie3DExploded;
                foreach (var side in sides.Elements().ToList())
                {
                    side.Remove();
                    var seen = side.Name.LocalName == "view3D";
                    var kept = had.GetValueOrDefault(side.Name) is { } old && !(seen && above) ? old : side;
                    plot.AddBeforeSelf(kept);
                    if (kept != side)
                    {
                        if (seen && pie != leaning)
                            Set(kept, "rotY", pie ? "0" : "20", ViewOrder);
                        continue;
                    }
                    if (seen && !above)
                    {
                        // A pie leans over, turned as it was.
                        var deep = chart.Said("view")?.Split(' ');
                        Set(side, "rotX", pie && round ? "75" : deep?[0] ?? "15", ViewOrder);
                        Set(side, "rotY", pie ? angle : deep?[1] ?? "20", ViewOrder);
                        Set(side, "depthPercent", deep?[2], ViewOrder);
                    }
                    chart.Freshen(side);
                }
            }
        }, true);
    }

    public static readonly string[] ViewOrder = ["rotX", "hPercent", "rotY", "depthPercent", "rAngAx", "perspective", "extLst"];

    static bool IsNamed(XElement axis) => axis.Name.LocalName is "catAx" or "dateAx";

    /// <summary>Has the axes of a new plot area be those the chart has: what was set of them stays, whatever is measured along them now, at the side the new kind has them (measured).</summary>
    static void KeepAxes(Chart chart, XElement made, ChartKind kind)
    {
        var all = made.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToList();
        var series = made.Element(C + "serAx");
        var radar = kind is >= ChartKind.Radar and <= ChartKind.RadarFilled;
        foreach (var (had, fresh, values) in new[] { (chart.AxisElement(false, false), all.ElementAtOrDefault(0), false), (chart.AxisElement(true, false), all.ElementAtOrDefault(1), true), (chart.Plot.Element(C + "serAx"), series, false) })
        {
            if (fresh == null)
                continue;
            var kept = fresh;
            // Axes that are new look as those of new charts, and say nothing of where they cross.
            if (had == null)
                fresh.Elements(C + "crosses").Remove();
            else if (had.Name == fresh.Name || IsNamed(had) && IsNamed(fresh))
            {
                kept = new XElement(had);
                foreach (var name in new[] { "axId", "crossAx", "axPos" })
                    Set(kept, name, Val(fresh, name), Axis);
                if (fresh.Element(C + "crossBetween") != null)
                    Set(kept, "crossBetween", Val(fresh, "crossBetween"), Axis);
                // What is seen from above tells no heights.
                if (values && kind is ChartKind.Contour or ChartKind.ContourWireframe)
                    Set(kept, "tickLblPos", "none", Axis);
                if (kept.Element(C + "numFmt") is { } format && (string?)format.Attribute("sourceLinked") is "1" && fresh.Element(C + "numFmt") is { } usual)
                    format.ReplaceWith(new XElement(usual));
                if (fresh != series)
                    kept.Elements().Where(e => e.Name.LocalName is "tickLblSkip" or "tickMarkSkip").Remove();
                fresh.ReplaceWith(kept);
            }
            else
                Turn(had, fresh);
            // The rays of a radar are gridlines, which go with it.
            if (values || fresh == series || radar == (chart.Plot.Element(C + "radarChart") != null))
                continue;
            if (!radar)
                kept.Elements(C + "majorGridlines").Remove();
            else if (kept.Element(C + "majorGridlines") == null)
                Put(kept, chart.Made(ChartMarkup.Gridlines("majorGridlines", 15)), Axis);
        }
    }

    /// <summary>Has an axis of values be what one of categories was, or the other way round: numbers and their units go, all else stays.</summary>
    static void Turn(XElement had, XElement fresh)
    {
        foreach (var name in new[] { "delete", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crosses", "crossesAt" })
        {
            fresh.Elements(C + name).Remove();
            if (had.Element(C + name) is { } said)
                Put(fresh, new XElement(said), Axis);
        }
        fresh.Element(C + "numFmt")?.SetAttributeValue("sourceLinked", "1");
        Set(fresh.Element(C + "scaling")!, "orientation", Val(had.Element(C + "scaling"), "orientation"), ["logBase", "orientation", "max", "min"]);
        fresh.RemoveAnnotations<Looks.FreshLooks>();
    }

    /// <summary>Has the groups of a new plot area keep what the chart's have and theirs know: the room between columns, and the lines that drop from points.</summary>
    static void KeepSettings(Chart chart, XElement made)
    {
        static XElement? Spaced(XElement plot) => plot.Elements().FirstOrDefault(g => g.Name.LocalName is "barChart" or "bar3DChart" or "ofPieChart" && Val(g, "gapWidth") != null);
        if (Spaced(made) is { } bars && (Val(Spaced(chart.Plot), "gapWidth") ?? chart.Said("gap")) is { } room)
            Set(bars, "gapWidth", room, Group);
        foreach (var (name, kinds) in new[] { ("dropLines", new[] { "lineChart", "areaChart", "area3DChart", "line3DChart", "stockChart" }), ("firstSliceAng", ["pieChart", "doughnutChart"]), ("hiLowLines", ["lineChart"]), ("upDownBars", ["lineChart"]) })
        {
            if (GroupsOf(chart).Elements(C + name).FirstOrDefault() is { } kept && made.Elements().FirstOrDefault(g => kinds.Contains(g.Name.LocalName)) is { } group)
                Put(group, new XElement(kept), Group);
        }
        // What all labels of a pie show, those of another pie show too.
        if (GroupsOf(chart).FirstOrDefault(g => IsPie(g.Name.LocalName))?.Element(C + "dLbls") is { } said && made.Elements().FirstOrDefault(g => IsPie(g.Name.LocalName))?.Element(C + "dLbls") is { } anew)
        {
            foreach (var flag in said.Elements().Where(e => e.Name.LocalName.StartsWith("show", StringComparison.Ordinal)))
                Set(anew, flag.Name.LocalName, (string?)flag.Attribute("val") ?? "1", ChartXml.Labels);
        }

        static bool IsPie(string name) => name is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart";
    }

    /// <summary>
    /// Moves a series to a group of a kind on the first or the second axes, making and taking away groups and axes as needed. Among series it cannot stand with on its axes it goes to the other ones (measured).
    /// </summary>
    public static void Move(Chart chart, ChartSeries series, ChartKind kind, bool second)
    {
        var group = series.Element.Parent!;
        var (was, on) = (series.Kind, OnSecondAxis(chart, group));
        if (was == kind && on == second)
            return;
        // Balls and circles are told apart for each series.
        if (IsBubble(was) && IsBubble(kind) && on == second)
        {
            chart.Change(() => Set(series.Element, "bubble3D", kind == ChartKind.Bubble3D, Series), true);
            return;
        }
        var others = chart.AllSeries.Where(s => s.Index != series.Index).Select(s => (s.Kind, Second: s.OnSecondAxis)).ToList();
        if (others.Count == 0 && !second)
        {
            Convert(chart, kind, chart.Series);
            return;
        }
        if (was == kind && !Stands(kind, kind))
            throw new InvalidOperationException($"The series of a chart of the kind {kind} stand on one pair of axes.");
        // What becomes points leaves the others of its place, and what is none comes to no place of points alone (measured).
        var (asked, points) = (second, ChartMarkup.IsScatter(kind));
        List<ChartKind> At(bool place) => [.. others.Where(o => o.Second == place).Select(o => o.Kind)];
        if (was != kind && (points && !ChartMarkup.IsScatter(was) ? At(second).Count > 0 : At(second).Exists(o => Clashes(kind, o))))
            second = !second;
        if (!others.TrueForAll(o => Stands(kind, o.Kind)) || At(second).Exists(o => Clashes(kind, o)) || second != on && !points && At(second) is { Count: > 0 } met && met.TrueForAll(ChartMarkup.IsScatter))
            throw new UncombinedKindsException(kind);
        // An only series stands on the first axes, whatever is asked for.
        if (others.Count == 0)
            return;
        var count = PointsOf(chart, series);
        chart.Change(() =>
        {
            var places = GroupsOf(chart).ToDictionary(g => g, g => OnSecondAxis(chart, g));
            var name = ElementOf(kind);
            var moved = series.Element;
            var target = GroupsOf(chart).FirstOrDefault(g => places[g] == second && SortOf(chart.KindOf(g)) == SortOf(kind) && (g != group || others.Count > 0 && ChartSeries.In(g).Count() > 1));
            var made = target == null;
            target ??= chart.Made(ChartMarkup.Group(kind, [], "1", "2"));
            if (was == kind)
            {
                // On other axes the settings of its group go along, and hold for those it comes to.
                foreach (var setting in new[] { "gapWidth", "overlap", "firstSliceAng", "holeSize", "secondPieSize", "splitType", "splitPos" })
                    Set(target, setting, Val(group, setting), Group);
            }
            else if (made)
            {
                if (Val(target, "gapWidth") != null)
                {
                    var shared = ChartSeries.In(group).Count() > 1 ? Val(GroupsOf(chart).FirstOrDefault(g => g.Element(C + "gapWidth") != null), "gapWidth") ?? (IsRound(was) ? "100" : null) : null;
                    Set(target, "gapWidth", Val(group, "gapWidth") ?? shared ?? chart.Said("gap") ?? (chart.IsPlain ? Val(target, "gapWidth") : "150"), Group);
                }
                if (Val(target, "grouping") == "clustered")
                    target.Elements(C + "overlap").Remove();
                if (Val(target, "holeSize") != null)
                    Set(target, "holeSize", "50", Group);
                if (kind == ChartKind.BarOfPie)
                    target.Elements(C + "serLines").Remove();
            }
            else if (Val(chart.Made(ChartMarkup.Group(kind, [], "1", "2")), "grouping") is { } grouping)
            {
                Set(target, "grouping", grouping, Group);
                if (name == "barChart")
                    Set(target, "overlap", grouping == "clustered" ? Val(target, "overlap") == "100" ? chart.IsPlain ? "0" : "-27" : Val(target, "overlap") : "100", Group);
            }
            // A net among whose rays another kind comes shows their lines from then on, whatever they were (measured).
            foreach (var rays in made && was != kind ? GroupsOf(chart).Where(g => places[g] != second || g != target).Where(g => IsNet(chart.KindOf(g))).Select(g => AxesIn(chart).First(a => Val(a, "axId") == AxesOf(g)[0])).Where(a => a.Element(C + "majorGridlines") == null).ToList() : [])
                Put(rays, chart.Made(ChartMarkup.Gridlines("majorGridlines", 15)), Axis);
            var shaped = moved.Parent!.Name.LocalName == name && was.ToString().Replace("Stacked", "", StringComparison.Ordinal).Replace("Percent", "", StringComparison.Ordinal) == kind.ToString().Replace("Stacked", "", StringComparison.Ordinal).Replace("Percent", "", StringComparison.Ordinal)
                ? new XElement(moved) : Reshape(chart, series, kind, count);
            // Points without signs get some with a kind that has them.
            if (kind is ChartKind.Scatter or ChartKind.ScatterLinesMarkers or ChartKind.ScatterSmoothMarkers && (was is ChartKind.ScatterLines or ChartKind.ScatterSmooth or ChartKind.Line or ChartKind.LineStacked or ChartKind.LinePercent || ChartMarkup.IsStock(was))
                && chart.Made(ChartMarkup.Series(kind, series.Source, (int)(Number(moved, "order") ?? 0), count)).Element(C + "marker") is { } sign)
                Put(shaped, sign, Series);
            // The line points that came later do not show is a wider one (measured).
            if (kind == ChartKind.Scatter && was != kind)
                shaped.Element(C + "spPr")?.Element(A + "ln")?.SetAttributeValue("w", "25400");
            var axes = Axes(chart, second, series, kind, places);
            // Points left alone get the numbers of their x axis back.
            if (second != asked && At(on) is { Count: > 0 } left && left.TrueForAll(ChartMarkup.IsScatter) && AxesOf(group) is [var across, var upward, ..] && AxesIn(chart).First(a => Val(a, "axId") == across) is { Name.LocalName: not "valAx" } words)
            {
                Numbered(chart, words, left[0]);
                Set(AxesIn(chart).First(a => Val(a, "axId") == upward), "crossBetween", "midCat", Axis);
            }
            if (made)
            {
                target.Elements(C + "axId").Remove();
                target.Add(axes.Select(i => new XElement(C + "axId", new XAttribute("val", i))));
                // Each sort at its place, of one sort those of the first axes before the others. A new pie comes behind those there, but on the second axes before them (measured).
                places[target] = second;
                (int, bool) Rank(XElement g) => (RankOf(g), places[g]);
                var before = GroupsOf(chart).LastOrDefault(g => Rank(g).CompareTo(Rank(target)) is var order && (order < 0 || order == 0 && !(second && IsRound(kind))));
                if (before != null)
                    before.AddAfterSelf(target);
                else
                    GroupsOf(chart).First().AddBeforeSelf(target);
            }
            moved.Remove();
            // Of axes nothing stands on any more those that came second go.
            var staying = GroupsOf(chart).Where(g => g == target || ChartSeries.In(g).Any()).ToList();
            if (staying.TrueForAll(g => places[g] == second))
            {
                Unite(chart, second);
                staying.ForEach(g => places[g] = false);
            }
            var order = Number(shaped, "order") ?? 0;
            if (target.Elements(C + "ser").LastOrDefault(s => Number(s, "order") < order) is { } previous)
                previous.AddAfterSelf(shaped);
            else if (target.Elements(C + "ser").FirstOrDefault() is { } next)
                next.AddBeforeSelf(shaped);
            else
                Put(target, shaped, Group);
            Tidy(chart);
            var all = GroupsOf(chart).ToList();
            foreach (var one in all)
            {
                one.RemoveAnnotations<Place>();
                one.AddAnnotation(new Place(places[one]));
                // Beside other groups lines say that they can have signs, alone only those that begin with some.
                if (one.Name.LocalName == "lineChart" && (all.Count > 1 || chart.KindOf(one) is ChartKind.Line or ChartKind.LineStacked or ChartKind.LinePercent))
                    Set(one, "marker", all.Count > 1 ? "1" : null, Group);
            }
        }, true);
    }

    /// <summary>Makes an axis of categories one of x values.</summary>
    static XElement Numbered(Chart chart, XElement axis, ChartKind kind)
    {
        var turned = chart.Made(ChartMarkup.ValueAxis(kind, Val(axis, "axId")!, Val(axis, "crossAx")!, Val(axis, "axPos") ?? "b", "General", "midCat", gridlines: false));
        Turn(axis, turned);
        axis.ReplaceWith(turned);
        return turned;
    }

    /// <summary>The numbers of the axes at a place, made where it has none. A series that takes the place of others keeps their axes, whatever is measured along them now.</summary>
    static List<string> Axes(Chart chart, bool second, ChartSeries series, ChartKind kind, Dictionary<XElement, bool> places)
    {
        if (IsRound(kind))
            return [];
        var plot = chart.Plot;
        var (lying, marked, net) = (IsLying(kind), ChartMarkup.IsScatter(kind), IsNet(kind));
        XElement? Pair(bool place) => GroupsOf(chart).FirstOrDefault(g => places.TryGetValue(g, out var on) && on == place && AxesOf(g).Count > 0);
        XElement Of(string id) => AxesIn(chart).First(a => Val(a, "axId") == id);
        if (Pair(second) is { } there)
        {
            var ids = AxesOf(there);
            var (along, up) = (Of(ids[0]), Of(ids[1]));
            var alone = !places.Any(p => p.Value == second && AxesOf(p.Key).Count > 0 && ChartSeries.In(p.Key).Any(s => s != series.Element));
            // The x axis of points becomes one of categories, and the other way round where nothing else has them.
            if (along.Name.LocalName != "valAx" && marked && alone)
                along = Numbered(chart, along, kind);
            else if (along.Name.LocalName == "valAx" && !marked)
            {
                var turned = chart.Made(ChartMarkup.CategoryAxis(ChartKind.Column, ids[0], ids[1], Val(along, "axPos") ?? "b", null, false));
                Turn(along, turned);
                along.ReplaceWith(turned);
                along = turned;
            }
            // The values of areas alone begin at the edge.
            if (kind is not (ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent) && (!marked || alone))
                Set(up, "crossBetween", marked ? "midCat" : "between", Axis);
            if (alone)
            {
                Set(along, "axPos", (lying, Val(along, "axPos")) switch { (true, "b") => "l", (true, "t") => "r", (false, "l") => "b", (false, "r") => "t", var (_, side) => side }, Axis);
                Set(up, "axPos", net ? "l" : (lying, Val(up, "axPos")) switch { (true, "l") => "b", (true, "r") => "t", (false, "b") => "l", (false, "t") => "r", var (_, side) => side }, Axis);
            }
            if (net && !IsNet(series.Kind) && along.Element(C + "majorGridlines") == null)
                Put(along, chart.Made(ChartMarkup.Gridlines("majorGridlines", 15)), Axis);
            return ids;
        }
        var used = plot.Descendants(C + "axId").Select(e => (string?)e.Attribute("val")).ToHashSet();
        var number = 111111104;
        string Free()
        {
            while (!used.Add(number.ToString(CultureInfo.InvariantCulture)))
                number++;
            return number.ToString(CultureInfo.InvariantCulture);
        }
        var (category, value) = (Free(), Free());
        var source = ChartSource.Of(chart.Sheet, [series.Source]);
        XElement across, upward;
        // Nets beside areas have the values of those begin between two categories, too.
        if (net && Pair(!second) is { } beneath)
            Set(Of(AxesOf(beneath)[1]), "crossBetween", IsScatterGroup(beneath) ? "midCat" : "between", Axis);
        if (Pair(!second) is not { } other)
        {
            // Among pies there are none yet: they look as those of new charts, and say nothing of where they cross.
            var fresh = ChartMarkup.Barely(chart.Made(ChartMarkup.PlotArea(kind, source)));
            var both = fresh.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).Take(2).ToList();
            both.Remove();
            (across, upward) = (both[0], both[1]);
            // The x axis of points looks as that of values.
            if (marked)
            {
                across = chart.Made(ChartMarkup.ValueAxis(ChartKind.Column, category, value, "b", source.CategoryFormat ?? "General", "midCat"));
                Set(across, "majorTickMark", "out", Axis);
                Put(across, ChartMarkup.Parse(ChartMarkup.Properties(ChartMarkup.Plain)), Axis);
                if (across.Annotation<Looks.FreshLooks>() is { } looks)
                    looks.Shape = null;
            }
            foreach (var (axis, own, cross) in new[] { (across, category, value), (upward, value, category) })
            {
                Set(axis, "axId", own, Axis);
                Set(axis, "crossAx", cross, Axis);
                axis.Elements(C + "crosses").Remove();
            }
            // The first net among pies has no lines between its rays, with the second they come (measured).
            if (net)
                across.Elements(C + "majorGridlines").Remove();
        }
        else
        {
            var primary = Of(AxesOf(other)[0]);
            var (nets, prices) = (IsNet(chart.KindOf(other)), ChartMarkup.IsStock(chart.KindOf(other)));
            var between = marked ? "midCat" : kind is ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent ? Val(Of(AxesOf(other)[1]), "crossBetween") ?? "midCat" : "between";
            // In a chart that began with points the axes of values have lines, whatever stands on them.
            var lined = (string?)Of(AxesOf(other)[1]).Element(C + "spPr")?.Element(A + "ln")?.Element(A + "solidFill")?.Descendants(A + "lumMod").FirstOrDefault()?.Attribute("val") == "25000";
            upward = chart.Made(ChartMarkup.ValueAxis(lined ? ChartKind.Scatter : ChartKind.Column, value, category, (lying, net || nets) switch { (true, false) => "t", (true, true) => "b", (false, true) => "l", _ => "r" }, source.ValueFormat, between, "max", false));
            Set(upward, "majorTickMark", "out", Axis);
            // The hidden axis of the categories is one as the first: of categories, of dates, or of x values. What becomes points among columns gets one of its own that shows (measured: vbaexcel3/11, Mixed), but not
            // among bars, nets and prices.
            var shown = net || marked && series.Kind != kind && primary.Name.LocalName != "valAx" && Val(primary, "axPos") is not ("l" or "r") && !nets && !prices;
            var side = lying ? "l" : marked && shown ? "t" : "b";
            across = marked || primary.Name.LocalName == "valAx" && !net
                ? chart.Made(ChartMarkup.ValueAxis(ChartKind.Scatter, category, value, marked ? side : "t", null, "midCat", "max", false))
                : chart.Made(ChartMarkup.CategoryAxis(net ? ChartKind.Radar : lying ? ChartKind.Bar : ChartKind.Column, category, value, side, (string?)primary.Element(C + "numFmt")?.Attribute("formatCode"), primary.Name.LocalName == "dateAx" && !net, !shown));
            Set(across, "majorTickMark", marked || net ? "out" : Val(across, "majorTickMark"), Axis);
            Set(across, "delete", !shown, Axis);
            if (net)
            {
                Put(across, chart.Made(ChartMarkup.Gridlines("majorGridlines", 15)), Axis);
                Set(across, "crosses", "max", Axis);
            }
            // Beside nets, and nets beside others, say nothing of where they cross.
            if (nets != net)
                upward.Elements(C + "crosses").Remove();
            if (nets != net || !shown && (prices || nets || marked || primary.Element(C + "crosses") == null))
                across.Elements(C + "crosses").Remove();
        }
        if (AxesIn(chart).LastOrDefault() is { } end)
            end.AddAfterSelf(upward, across);
        else
            GroupsOf(chart).Last().AddAfterSelf(upward, across);
        return [category, value];
    }

    /// <summary>Takes away groups without series and axes without groups.</summary>
    static void Tidy(Chart chart)
    {
        var plot = chart.Plot;
        GroupsOf(chart).Where(g => !ChartSeries.In(g).Any()).ToList().ForEach(g =>
        {
            // The last group stays, for series to come.
            if (GroupsOf(chart).Count() > 1)
                g.Remove();
        });
        var used = GroupsOf(chart).SelectMany(AxesOf).ToHashSet();
        plot.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && !used.Contains(Val(e, "axId") ?? "")).Remove();
        // The axes left are the first ones: the values' goes back to its side.
        if (GroupsOf(chart).Select(AxesOf).Where(a => a.Count > 0).Select(a => a[0]).Distinct().Count() == 1 && chart.AxisElement(true, false) is { } value && Val(value, "crosses") == "max" && chart.AxisElement(false, false) is { } category && Flag(category, "delete", false))
        {
            Set(value, "crosses", "autoZero", Axis);
            Set(value, "axPos", "l", Axis);
            Set(category, "delete", false, Axis);
        }
    }

    /// <summary>Takes a series out of its chart.</summary>
    public static void Remove(Chart chart, XElement series)
    {
        if (series.Name.Namespace == ChartExtensions.C15)
        {
            var (extension, list) = (series.Parent!.Parent!, series.Parent.Parent!.Parent!);
            series.Parent.Remove();
            if (!extension.HasElements)
                extension.Remove();
            if (!list.HasElements)
                list.Remove();
        }
        else
        {
            var places = GroupsOf(chart).ToDictionary(g => g, g => OnSecondAxis(chart, g));
            series.Remove();
            if (GroupsOf(chart).Where(g => ChartSeries.In(g).Any()).Select(g => places[g]).Distinct().Count() == 1)
                Unite(chart, false);
        }
        Tidy(chart);
        var place = 0;
        foreach (var left in chart.AllSeries)
            Set(left.Element, "order", (place++).ToString(CultureInfo.InvariantCulture), Series);
    }

    /// <summary>Gives each point of a series a color of its own, or all of them the series'.</summary>
    public static void Vary(Chart chart, XElement series, ChartKind kind, bool vary)
    {
        series.Elements(C + "dPt").Remove();
        if (ChartMarkup.IsPie(kind) || series.Element(C + "marker") != null || chart.IsPlain)
            return;
        var index = (int)(Number(series, "idx") ?? 0);
        if (!vary)
        {
            Put(series, ChartMarkup.Parse(ChartMarkup.Properties($"{ChartMarkup.Accent(index)}<a:ln><a:noFill/></a:ln><a:effectLst/>")), Series);
            chart.Freshen(series);
            return;
        }
        series.Elements(C + "spPr").Remove();
        var points = PointsOf(chart, new ChartSeries(chart, series));
        var made = Enumerable.Range(0, Math.Min(points, 1000)).Select(i => chart.Made(
            $"<c:dPt><c:idx val=\"{i.ToString(CultureInfo.InvariantCulture)}\"/><c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/>{ChartMarkup.Properties($"{ChartMarkup.Accent(i)}<a:ln><a:noFill/></a:ln><a:effectLst/>")}</c:dPt>")).ToList();
        if (series.Elements().LastOrDefault(e => Array.IndexOf(Series, e.Name.LocalName) is >= 0 and var at && at < Array.IndexOf(Series, "dPt")) is { } before)
            before.AddAfterSelf(made);
    }
}
