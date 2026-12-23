using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Html;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// An Office 2016 chart (cx:chartSpace, catalog: chart.ex): its data blocks (category levels, the leaves first,
/// color categories, entity IDs and numbers by dimension type), its series with their layouts (waterfall, funnel,
/// clusteredColumn with binning or aggregation, paretoLine, boxWhisker, treemap, sunburst, regionMap), format
/// overrides and its axes.
/// </summary>
sealed class ChartExModel
{
    public static readonly XNamespace Cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";

    public required XElement Space { get; init; }
    public required XElement Chart { get; init; }
    public Dictionary<int, ExData> Data { get; } = [];
    public List<ExSeries> Series { get; } = [];
    public Dictionary<int, XElement> FormatOverrides { get; } = [];

    public XElement? PlotArea => Chart.Element(Cx + "plotArea");
    public XElement? Title => Chart.Element(Cx + "title");
    public XElement? Legend => Chart.Element(Cx + "legend");

    /// <summary>All non-hidden series in document order (falling back to all series only where every series is hidden).</summary>
    public List<ExSeries> VisibleSeries => Series.Where(s => !s.Hidden).ToList();

    /// <summary>An axis by id (0 categories, 1 values, 2 the secondary values of Pareto lines).</summary>
    public XElement? Axis(int id) => PlotArea?.Elements(Cx + "axis").FirstOrDefault(a => (int?)a.Attribute("id") == id);

    /// <summary>All axes declared in the plot area.</summary>
    public IEnumerable<XElement> Axes => PlotArea?.Elements(Cx + "axis") ?? [];

    /// <summary>The category axis of a series (by axisId and catScaling, falling back to axis 0 or the first catScaling axis).</summary>
    public XElement? CategoryAxis(ExSeries? series = null)
    {
        if (series != null)
        {
            foreach (var id in series.AxisIdsList)
            {
                if (Axis(id) is { } ax && ax.Element(Cx + "catScaling") != null)
                    return ax;
            }
        }
        return Axes.FirstOrDefault(a => a.Element(Cx + "catScaling") != null) ?? Axis(0);
    }

    /// <summary>The primary value axis of a series (by axisId and valScaling, falling back to axis 1 or the first valScaling axis).</summary>
    public XElement? ValueAxis(ExSeries? series = null)
    {
        if (series != null)
        {
            foreach (var id in series.AxisIdsList)
            {
                if (Axis(id) is { } ax && ax.Element(Cx + "valScaling") != null)
                    return ax;
            }
        }
        return Axis(1)?.Element(Cx + "valScaling") != null ? Axis(1) : Axes.FirstOrDefault(a => a.Element(Cx + "valScaling") != null) ?? Axis(1);
    }

    /// <summary>The secondary value axis of a series (e.g. Pareto line percentage axis).</summary>
    public XElement? SecondaryValueAxis(ExSeries? series = null)
    {
        if (series != null)
        {
            foreach (var id in series.AxisIdsList)
            {
                if (Axis(id) is { } ax && ax.Element(Cx + "valScaling") != null)
                    return ax;
            }
        }
        return Axis(2) ?? Axes.Where(a => a.Element(Cx + "valScaling") != null).Skip(1).FirstOrDefault();
    }

    /// <summary>The layout of the chart: the first visible series' (waterfall, funnel, clusteredColumn …).</summary>
    public string Layout => (VisibleSeries.FirstOrDefault() ?? Series.FirstOrDefault())?.Layout ?? "";

    public static ChartExModel? Read(XDocument document)
    {
        var space = document.Root;
        var chart = space?.Element(Cx + "chart");
        if (space == null || space.Name != Cx + "chartSpace" || chart == null)
            return null;
        var model = new ChartExModel { Space = space, Chart = chart };
        foreach (var data in space.Element(Cx + "chartData")?.Elements(Cx + "data") ?? [])
        {
            var block = new ExData();
            foreach (var dimension in data.Elements(Cx + "strDim"))
            {
                var dimType = (string?)dimension.Attribute("type") ?? "cat";
                if (dimType == "cat")
                {
                    foreach (var level in dimension.Elements(Cx + "lvl"))
                        block.Levels.Add(Points<string?>(level, v => v));
                }
                else if (dimType == "colorStr")
                {
                    if (dimension.Element(Cx + "lvl") is { } level)
                        block.ColorCategories = Points<string?>(level, v => v);
                }
                else if (dimType == "entityId")
                {
                    if (dimension.Element(Cx + "lvl") is { } level)
                        block.EntityIds = Points<string?>(level, v => v);
                }
            }
            foreach (var dimension in data.Elements(Cx + "numDim"))
            {
                var type = (string?)dimension.Attribute("type") ?? "val";
                var level = dimension.Element(Cx + "lvl");
                if (level == null)
                    continue;
                block.Numbers[type] = Points(level, v => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : (double?)null);
                block.Formats[type] = (string?)level.Attribute("formatCode") ?? "General";
            }
            model.Data[(int?)data.Attribute("id") ?? 0] = block;
        }
        foreach (var ovr in space.Element(Cx + "fmtOvrs")?.Elements(Cx + "fmtOvr") ?? [])
        {
            if ((int?)ovr.Attribute("idx") is { } idx && ovr.Element(Cx + "spPr") is { } spPr)
                model.FormatOverrides[idx] = spPr;
        }
        var index = 0;
        foreach (var series in model.PlotArea?.Element(Cx + "plotAreaRegion")?.Elements(Cx + "series") ?? [])
        {
            var tx = series.Element(Cx + "tx");
            var name = tx?.Element(Cx + "txData")?.Element(Cx + "v")?.Value
                ?? (tx?.Element(Cx + "rich") is { } rich ? string.Concat(rich.Descendants(Ns.A + "t").Select(t => t.Value)) : null);
            var axisIds = series.Elements(Cx + "axisId").Select(e => (int?)e.Attribute("val") ?? (int.TryParse(e.Value, out var parsed) ? parsed : -1))
                .Where(id => id >= 0).ToList();
            model.Series.Add(new ExSeries(
                series,
                (string?)series.Attribute("layoutId") ?? "",
                (int?)series.Element(Cx + "dataId")?.Attribute("val") ?? 0,
                name,
                (string?)series.Attribute("hidden") is "1" or "true",
                index++,
                (int?)series.Attribute("formatIdx"),
                (int?)series.Attribute("ownerIdx"),
                axisIds));
        }
        return model;
    }

    static List<T> Points<T>(XElement level, Func<string, T> parse)
    {
        var count = (int?)level.Attribute("ptCount") ?? 0;
        foreach (var pt in level.Elements(Cx + "pt"))
        {
            if ((int?)pt.Attribute("idx") is { } idx && idx + 1 > count)
                count = idx + 1;
        }
        var points = Enumerable.Repeat(default(T)!, Math.Clamp(count, 0, ChartModel.MostPoints)).ToList();
        foreach (var pt in level.Elements(Cx + "pt"))
        {
            var idx = (int?)pt.Attribute("idx") ?? -1;
            if (idx >= 0 && idx < points.Count)
                points[idx] = parse(pt.Value);
        }
        return points;
    }
}

/// <summary>A data block: its category levels (leaves first), color categories, entity IDs and numbers by type (val, size, colorVal …).</summary>
sealed class ExData
{
    public List<List<string?>> Levels { get; } = [];
    public List<string?> ColorCategories { get; set; } = [];
    public List<string?> EntityIds { get; set; } = [];
    public Dictionary<string, List<double?>> Numbers { get; } = [];
    public Dictionary<string, string> Formats { get; } = [];

    public List<double?> Values => Numbers.TryGetValue("val", out var v) ? v
        : Numbers.TryGetValue("size", out var s) ? s
        : Numbers.TryGetValue("colorVal", out var c) ? c
        : Numbers.TryGetValue("y", out var y) ? y
        : Numbers.Values.FirstOrDefault() ?? [];

    public string Format => NormalizeFormat(Formats.TryGetValue("val", out var f) ? f
        : Formats.TryGetValue("size", out var s) ? s
        : Formats.TryGetValue("colorVal", out var c) ? c
        : Formats.Values.FirstOrDefault() ?? "General");

    static string NormalizeFormat(string format) =>
        string.IsNullOrWhiteSpace(format) || format.Equals("Standard", StringComparison.OrdinalIgnoreCase) ? "General" : format;

    public int Count => Math.Max(Math.Max(Values.Count, Levels.Count > 0 ? Levels[0].Count : 0), Math.Max(ColorCategories.Count, EntityIds.Count));

    /// <summary>The leaf category of point <paramref name="i"/>.</summary>
    public string Category(int i) => Levels.Count > 0 && i < Levels[0].Count ? Levels[0][i] ?? "" : (i + 1).ToString(CultureInfo.InvariantCulture);
}

/// <summary>A series: its element, layout, data block, name, whether hidden, its place, format index, owner index and axis IDs.</summary>
sealed record ExSeries(
    XElement Element,
    string Layout,
    int DataId,
    string? Name,
    bool Hidden,
    int Index,
    int? FormatIdx = null,
    int? OwnerIdx = null,
    List<int>? AxisIds = null)
{
    public XElement? LayoutProperties => Element.Element(ChartExModel.Cx + "layoutPr");
    public List<int> AxisIdsList => AxisIds ?? [];
    public XElement? DataPoint(int idx) => Element.Elements(ChartExModel.Cx + "dataPt").FirstOrDefault(p => (int?)p.Attribute("idx") == idx);
}
