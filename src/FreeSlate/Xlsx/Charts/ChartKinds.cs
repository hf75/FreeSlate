using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts;

using static ChartXml;

/// <summary>Series that go from one kind of chart to another, and from one pair of axes to the other.</summary>
static class ChartKinds
{
    static IEnumerable<XElement> GroupsOf(Chart chart) => chart.Plot.Elements().Where(e => Groups.Contains(e.Name.LocalName));

    static List<string> AxesOf(XElement group) => [.. group.Elements(C + "axId").Select(e => (string?)e.Attribute("val") ?? "")];

    public static bool OnSecondAxis(Chart chart, XElement group) => AxesOf(group) is [var own, ..] && GroupsOf(chart).Select(AxesOf).FirstOrDefault(a => a.Count > 0) is { } first && !first.Contains(own);

    /// <summary>The element a kind's series stand in.</summary>
    static string ElementOf(ChartKind kind) => ChartMarkup.Parse(ChartMarkup.Group(kind, [], "1", "2")).Name.LocalName;

    /// <summary>The kinds whose series can share a chart with others.</summary>
    static bool Combines(ChartKind kind) => kind is ChartKind.Column or ChartKind.ColumnStacked or ChartKind.ColumnPercent or >= ChartKind.Line and <= ChartKind.LineMarkersPercent
        or ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers || IsLying(kind) || IsRound(kind);

    static bool IsLying(ChartKind kind) => kind is ChartKind.Bar or ChartKind.BarStacked or ChartKind.BarPercent;

    /// <summary>The kinds that have no axes and can stand among others.</summary>
    static bool IsRound(ChartKind kind) => kind is ChartKind.Pie or ChartKind.PieExploded or ChartKind.Doughnut or ChartKind.DoughnutExploded;

    /// <summary>Whether series of a kind cannot share their axes with those of another: bars, whose categories stand at the side, and points among categories (measured).</summary>
    static bool Clashes(ChartKind kind, ChartKind other) => !IsRound(kind) && !IsRound(other) && (IsLying(kind) != IsLying(other) || ChartMarkup.IsScatter(kind) && !ChartMarkup.IsScatter(other));

    /// <summary>A series made anew in another kind: it keeps its name, its color where that is not the one of its place, its labels, trend lines and error bars.</summary>
    static XElement Reshape(Chart chart, ChartSeries series, ChartKind kind, int points)
    {
        var old = series.Element;
        var made = chart.Made(ChartMarkup.Series(kind, series.Source, (int)(Number(old, "order") ?? 0), points));
        if (old.Element(C + "tx") is { } name)
            Put(made, new XElement(name), Series);
        var target = ChartMarkup.Parse(ChartMarkup.Group(kind, [], "1", "2"));
        chart.HandOn(old, made, target);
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

    /// <summary>Moves a series to a group of a kind on the first or the second axes, making and taking away groups and axes as needed.</summary>
    public static void Move(Chart chart, ChartSeries series, ChartKind kind, bool second)
    {
        var group = series.Element.Parent!;
        var (was, on) = (KindOf(group), OnSecondAxis(chart, group));
        if (was == kind && on == second)
            return;
        var others = chart.AllSeries.Where(s => s.Index != series.Index).ToList();
        if (others.Count == 0 && !second)
        {
            Convert(chart, kind, chart.Series);
            return;
        }
        // Bubbles and nets go to second axes among themselves.
        var alike = kind is ChartKind.Bubble or >= ChartKind.Radar and <= ChartKind.RadarFilled && others.TrueForAll(o => ElementOf(o.Kind) == ElementOf(kind));
        if (!alike && (!Combines(kind) || !others.TrueForAll(o => Combines(o.Kind))))
            throw new InvalidOperationException($"Some chart types cannot be combined with other chart types: {(Combines(kind) ? others.Find(o => !Combines(o.Kind))!.Kind : kind)}.");
        second = !IsRound(kind) && (second || others.Exists(o => !o.OnSecondAxis && Clashes(kind, o.Kind)));
        if (second && others.TrueForAll(o => o.OnSecondAxis || IsRound(o.Kind)))
            throw new InvalidOperationException("A chart needs a series on its first axes.");
        var points = PointsOf(chart, series);
        chart.Change(() =>
        {
            var plot = chart.Plot;
            var name = ElementOf(kind);
            var moved = series.Element;
            var fresh = chart.Made(ChartMarkup.Group(kind, [], "1", "2"));
            if (Val(fresh, "gapWidth") != null)
                Set(fresh, "gapWidth", chart.Said("gap") ?? (chart.IsPlain ? Val(fresh, "gapWidth") : "150"), Group);
            var shaped = moved.Parent!.Name.LocalName == name && was.ToString().Replace("Stacked", "", StringComparison.Ordinal).Replace("Percent", "", StringComparison.Ordinal) == kind.ToString().Replace("Stacked", "", StringComparison.Ordinal).Replace("Percent", "", StringComparison.Ordinal)
                ? new XElement(moved) : Reshape(chart, series, kind, points);
            var ids = Axes(chart, second, series, kind);
            var target = GroupsOf(chart).FirstOrDefault(g => g.Name.LocalName == name && AxesOf(g).SequenceEqual(ids));
            if (target == null)
            {
                target = fresh;
                target.Elements(C + "axId").Remove();
                target.Add(ids.Select(i => new XElement(C + "axId", new XAttribute("val", i))));
                if (name == "lineChart")
                    Set(target, "marker", true, Group);
                // Those of the second axes lie over those of the first, areas beneath columns beneath lines.
                (bool, int) Rank(XElement g) => (g == target ? second : OnSecondAxis(chart, g), Array.IndexOf(Groups, g.Name.LocalName));
                var before = GroupsOf(chart).LastOrDefault(g => Rank(g).CompareTo(Rank(target)) <= 0);
                target.Elements(C + "axId").Where(e => IsRound(kind)).Remove();
                if (before != null)
                    before.AddAfterSelf(target);
                else
                    GroupsOf(chart).First().AddBeforeSelf(target);
            }
            else if (Val(fresh, "grouping") is { } grouping)
            {
                Set(target, "grouping", grouping, Group);
                if (name == "barChart")
                    Set(target, "overlap", grouping == "clustered" ? Val(target, "overlap") == "100" ? chart.IsPlain ? "0" : "-27" : Val(target, "overlap") : "100", Group);
            }
            moved.Remove();
            var order = Number(shaped, "order") ?? 0;
            if (target.Elements(C + "ser").LastOrDefault(s => Number(s, "order") < order) is { } previous)
                previous.AddAfterSelf(shaped);
            else if (target.Elements(C + "ser").FirstOrDefault() is { } next)
                next.AddBeforeSelf(shaped);
            else
                Put(target, shaped, Group);
            Tidy(chart);
        }, true);
    }

    /// <summary>The numbers of the first or the second pair of axes, the second made where the chart has none.</summary>
    static List<string> Axes(Chart chart, bool second, ChartSeries series, ChartKind kind)
    {
        if (IsRound(kind))
            return [];
        var plot = chart.Plot;
        var all = GroupsOf(chart).Where(g => g != series.Element.Parent || ChartSeries.In(g).Count() > 1).Select(AxesOf).Where(a => a.Count > 0).ToList();
        if (all.Count == 0)
        {
            // Among pies there are none yet.
            var made = ChartMarkup.Barely(chart.Made(ChartMarkup.PlotArea(kind, ChartSource.Of(chart.Sheet, [series.Source]))));
            var axes = made.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ToList();
            axes.Remove();
            plot.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).Remove();
            GroupsOf(chart).Last().AddAfterSelf(axes);
            return [.. axes.Take(2).Select(a => Val(a, "axId")!)];
        }
        var first = all[0];
        if (!second)
        {
            // The x axis of points becomes one of categories.
            if (!ChartMarkup.IsScatter(kind) && chart.AxisElement(false, false) is { Name.LocalName: "valAx" } points)
            {
                var named = chart.Made(ChartMarkup.CategoryAxis(ChartKind.Column, first[0], first[1], "b", null, false));
                Turn(points, named);
                points.ReplaceWith(named);
            }
            // The values of areas alone begin at the edge.
            if (chart.AxisElement(true, false) is { } values && kind is not (ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent) && !ChartMarkup.IsScatter(kind))
                Set(values, "crossBetween", "between", Axis);
            return first;
        }
        if (all.Find(a => !first.Contains(a[0])) is { } had)
            return had;
        var used = plot.Descendants(C + "axId").Select(e => (string?)e.Attribute("val")).ToHashSet();
        var number = 111111104;
        string Free()
        {
            while (!used.Add(number.ToString(CultureInfo.InvariantCulture)))
                number++;
            return number.ToString(CultureInfo.InvariantCulture);
        }
        var (category, value) = (Free(), Free());
        var primary = chart.AxisElement(false, false)!;
        var format = ChartSource.Of(chart.Sheet, [series.Source]).ValueFormat;
        var lying = kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent;
        var marked = ChartMarkup.IsScatter(kind);
        var beside = chart.Made(ChartMarkup.ValueAxis(lying ? ChartKind.Bar : ChartKind.Column, value, category, lying ? "t" : "r", format, marked || kind is ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent ? "midCat" : "between", "max", false));
        Set(beside, "majorTickMark", "out", Axis);
        // The hidden axis of the categories is one as the first: of categories, of dates, or of x values. Points among columns get one of their own that shows (measured: vbaexcel3/11, Mixed), but not among bars.
        var along = marked || primary.Name.LocalName == "valAx"
            ? chart.Made(ChartMarkup.ValueAxis(ChartKind.Scatter, category, value, "t", null, "midCat", "max", false))
            : chart.Made(ChartMarkup.CategoryAxis(lying ? ChartKind.Bar : ChartKind.Column, category, value, lying ? "l" : "b", (string?)primary.Element(C + "numFmt")?.Attribute("formatCode"), primary.Name.LocalName == "dateAx", true));
        if (marked)
            Set(along, "majorTickMark", "out", Axis);
        Set(along, "delete", !(marked && primary.Name.LocalName != "valAx" && Val(primary, "axPos") is not ("l" or "r")), Axis);
        plot.Elements().Last(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).AddAfterSelf(beside, along);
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
            series.Remove();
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
