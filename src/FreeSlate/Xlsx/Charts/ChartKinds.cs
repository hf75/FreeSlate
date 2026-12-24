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
        or ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers;

    /// <summary>A series made anew in another kind: it keeps its name, its color where that is not the one of its place, its labels, trend lines and error bars.</summary>
    static XElement Reshape(Chart chart, ChartSeries series, ChartKind kind, int points)
    {
        var old = series.Element;
        var made = chart.Made(ChartMarkup.Series(kind, series.Source, (int)(Number(old, "order") ?? 0), points));
        if (old.Element(C + "tx") is { } name)
            Put(made, new XElement(name), Series);
        var target = ChartMarkup.Parse(ChartMarkup.Group(kind, [], "1", "2"));
        if (series.Color is { } color && !XNode.DeepEquals(ShapeColors.Fill(color), ChartMarkup.Parse(ChartMarkup.Accent(series.Index))) && !ChartMarkup.IsPie(kind))
        {
            var fill = ShapeColors.Fill(color);
            var usual = ChartMarkup.Parse(ChartMarkup.Accent(series.Index)).ToString();
            foreach (var painted in made.Descendants(A + "solidFill").Where(f => f.ToString() == usual).ToList())
                painted.ReplaceWith(new XElement(fill));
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
            var made = chart.Made(ChartMarkup.PlotArea(kind, source));
            // Each series in the shape of the new kind, where the new plot area has one for it.
            var places = made.Descendants(C + "ser").ToList();
            for (var i = 0; i < places.Count; i++)
            {
                // The volume of a stock chart is columns, whatever the rest is.
                var shape = KindOf(places[i].Parent!) is var own && ChartMarkup.IsStock(kind) && own == ChartKind.Column ? own : kind;
                if (!ChartMarkup.IsStock(kind))
                    places[i].ReplaceWith(Reshape(chart, series[i], shape, source.Points));
            }
            foreach (var values in new[] { false, true })
            {
                var had = chart.AxisElement(values, false);
                var fresh = made.Elements().Where(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).ElementAtOrDefault(values ? 1 : 0);
                if (had == null || fresh == null)
                    continue;
                if (had.Name == fresh.Name || had.Name.LocalName is "catAx" or "dateAx" && fresh.Name.LocalName is "catAx" or "dateAx")
                {
                    // The axis stays as it is, at the side the new kind has it.
                    var kept = new XElement(had);
                    Set(kept, "axId", Val(fresh, "axId"), Axis);
                    Set(kept, "crossAx", Val(fresh, "crossAx"), Axis);
                    Set(kept, "axPos", Val(fresh, "axPos"), Axis);
                    if (fresh.Element(C + "crossBetween") != null)
                        Set(kept, "crossBetween", Val(fresh, "crossBetween"), Axis);
                    // What is seen from above tells no heights.
                    if (values && kind is (ChartKind.Contour or ChartKind.ContourWireframe))
                        Set(kept, "tickLblPos", "none", Axis);
                    if (kept.Element(C + "numFmt") is { } format && (string?)format.Attribute("sourceLinked") is "1" && fresh.Element(C + "numFmt") is { } usual)
                        format.ReplaceWith(new XElement(usual));
                    fresh.ReplaceWith(kept);
                }
                else if (had.Element(C + "title") is { } title)
                    Put(fresh, new XElement(title), Axis);
            }
            // Columns and bars keep the room between them.
            if (GroupsOf(chart).FirstOrDefault(g => g.Name.LocalName is "barChart" or "bar3DChart") is { } bars && Val(bars, "gapWidth") is { } gap && made.Element(bars.Name) is { } same)
                Set(same, "gapWidth", gap, Group);
            plot.Elements().Where(e => Groups.Contains(e.Name.LocalName) || e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).Remove();
            var pieces = made.Elements().Where(e => e.Name.LocalName is not ("layout" or "spPr")).ToList();
            if (plot.Element(C + "layout") is { } layout)
                layout.AddAfterSelf(pieces);
            else
                plot.AddFirst(pieces);
            // The view belongs to charts in three dimensions.
            var body = plot.Parent!;
            foreach (var name in new[] { "view3D", "floor", "sideWall", "backWall" })
                body.Elements(C + name).Remove();
            if (ChartMarkup.View(kind) is { Length: > 0 } view)
            {
                var sides = XElement.Parse($"<r xmlns:c=\"{ChartMarkup.C}\" xmlns:a=\"{ChartMarkup.A}\">{view}</r>");
                plot.AddBeforeSelf((chart.IsPlain ? ChartMarkup.Plainly(sides) : sides).Elements());
            }
        }, true);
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
        // Bars, bubbles and nets go to second axes among themselves.
        var alike = kind is ChartKind.Bar or ChartKind.BarStacked or ChartKind.BarPercent or ChartKind.Bubble or >= ChartKind.Radar and <= ChartKind.RadarFilled && others.TrueForAll(o => o.Kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent == kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent && ElementOf(o.Kind) == ElementOf(kind));
        if (!alike && (!Combines(kind) || !others.TrueForAll(o => Combines(o.Kind))))
            throw new InvalidOperationException($"Some chart types cannot be combined with other chart types: {(Combines(kind) ? others.Find(o => !Combines(o.Kind))!.Kind : kind)}.");
        if (second && others.TrueForAll(o => o.OnSecondAxis))
            throw new InvalidOperationException("A chart needs a series on its first axes.");
        var points = PointsOf(chart, series);
        chart.Change(() =>
        {
            var plot = chart.Plot;
            var name = ElementOf(kind);
            var moved = series.Element;
            var fresh = chart.Made(ChartMarkup.Group(kind, [], "1", "2"));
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
        var plot = chart.Plot;
        var all = GroupsOf(chart).Select(AxesOf).Where(a => a.Count > 0).ToList();
        var first = all[0];
        if (!second)
            return first;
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
        var values = chart.Made(ChartMarkup.ValueAxis(lying ? ChartKind.Bar : ChartKind.Column, value, category, lying ? "t" : "r", format, "between", "max", false));
        Set(values, "majorTickMark", "out", Axis);
        // The hidden axis of the categories is one as the first: of categories, of dates, or of x values. Points among columns get one of their own that shows (measured: vbaexcel3/11, Mixed).
        var points = ChartMarkup.IsScatter(kind);
        var along = points || primary.Name.LocalName == "valAx"
            ? chart.Made(ChartMarkup.ValueAxis(ChartKind.Scatter, category, value, "t", null, "midCat", "max", false))
            : chart.Made(ChartMarkup.CategoryAxis(lying ? ChartKind.Bar : ChartKind.Column, category, value, lying ? "l" : "b", (string?)primary.Element(C + "numFmt")?.Attribute("formatCode"), primary.Name.LocalName == "dateAx", true));
        Set(along, "delete", !(points && primary.Name.LocalName != "valAx"), Axis);
        plot.Elements().Last(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal)).AddAfterSelf(values, along);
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
            return;
        }
        series.Elements(C + "spPr").Remove();
        var points = PointsOf(chart, new ChartSeries(chart, series));
        var made = Enumerable.Range(0, Math.Min(points, 1000)).Select(i => ChartMarkup.Parse(
            $"<c:dPt><c:idx val=\"{i.ToString(CultureInfo.InvariantCulture)}\"/><c:invertIfNegative val=\"0\"/><c:bubble3D val=\"0\"/>{ChartMarkup.Properties($"{ChartMarkup.Accent(i)}<a:ln><a:noFill/></a:ln><a:effectLst/>")}</c:dPt>")).ToList();
        if (series.Elements().LastOrDefault(e => Array.IndexOf(Series, e.Name.LocalName) is >= 0 and var at && at < Array.IndexOf(Series, "dPt")) is { } before)
            before.AddAfterSelf(made);
    }
}
