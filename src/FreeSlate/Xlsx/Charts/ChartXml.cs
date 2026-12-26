using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Charts;

/// <summary>The order the parts of a chart stand in (ECMA-376 Part 1, 21.2.2), and reading and changing what they say.</summary>
static class ChartXml
{
    public static readonly XNamespace C = ChartMarkup.C;
    public static readonly XNamespace A = ChartMarkup.A;

    public static readonly string[] Space = ["date1904", "lang", "roundedCorners", "AlternateContent", "style", "clrMapOvr", "pivotSource", "protection", "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"];
    public static readonly string[] Body = ["title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"];
    public static readonly string[] Title = ["tx", "layout", "overlay", "spPr", "txPr", "extLst"];
    public static readonly string[] Legend = ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"];
    public static readonly string[] Axis =
    [
        "axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt",
        "auto", "lblAlgn", "lblOffset", "baseTimeUnit", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "crossBetween", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "dispUnits", "extLst",
    ];
    public static readonly string[] Scaling = ["logBase", "orientation", "max", "min", "extLst"];
    public static readonly string[] Series =
    [
        "idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "xVal", "val", "yVal", "smooth", "shape", "bubbleSize", "bubble3D", "extLst",
    ];
    public static readonly string[] Point = ["idx", "invertIfNegative", "marker", "bubble3D", "explosion", "spPr", "pictureOptions", "extLst"];
    public static readonly string[] Labels =
    [
        "dLbl", "delete", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst",
    ];
    public static readonly string[] Marker = ["symbol", "size", "spPr", "extLst"];
    public static readonly string[] Group =
    [
        "wireframe", "barDir", "ofPieType", "radarStyle", "scatterStyle", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "splitType", "splitPos", "custSplit", "secondPieSize", "serLines", "gapDepth", "shape",
        "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "bubble3D", "bubbleScale", "showNegBubbles", "sizeRepresents", "firstSliceAng", "holeSize", "bandFmts", "axId", "extLst",
    ];

    /// <summary>The kinds of groups in the order they lie: areas beneath columns beneath lines beneath points.</summary>
    public static readonly string[] Groups =
    [
        "areaChart", "area3DChart", "surfaceChart", "surface3DChart", "doughnutChart", "ofPieChart", "pieChart", "pie3DChart", "radarChart", "barChart", "bar3DChart", "stockChart", "lineChart", "line3DChart", "scatterChart", "bubbleChart",
    ];

    public static string Text(double value) => ChartCaches.Number(value);

    public static string? Val(XElement? parent, string name) => (string?)parent?.Element(C + name)?.Attribute("val");

    public static double? Number(XElement? parent, string name) => SheetSections.Number(parent?.Element(C + name), "val");

    /// <summary>
    /// The series of some groups in the order the chart shows them: those of a group follow each other as the file lists them, whatever numbers they have themselves
    /// (measured in all three programs), and these numbers only say how the groups' are mixed.
    /// </summary>
    public static IEnumerable<XElement> Ordered(IEnumerable<XElement> groups) => groups
        .Select(g => g.Elements(C + "ser").ToList())
        .SelectMany(all => all.Zip(all.Select(s => Number(s, "order") ?? 0).Order()))
        .OrderBy(s => s.Second).Select(s => s.First);

    public static bool Flag(XElement? parent, string name, bool usual) => parent?.Element(C + name) is { } element ? SheetSections.Flag(element, "val", true) : usual;

    /// <summary>Gives an element's child a value, made at its place; null takes the child away.</summary>
    public static void Set(XElement parent, string name, string? value, string[] order)
    {
        if (value == null)
            parent.Elements(C + name).Remove();
        else
            SheetSections.Child(parent, name, order).SetAttributeValue("val", value);
    }

    public static void Set(XElement parent, string name, bool value, string[] order) => Set(parent, name, value ? "1" : "0", order);

    /// <summary>Puts a child in at its place among the names in order, in place of one the element has.</summary>
    public static void Put(XElement parent, XElement child, string[] order)
    {
        parent.Elements(child.Name).Remove();
        var rank = Array.IndexOf(order, child.Name.LocalName);
        if (parent.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is >= 0 and var at && at < rank) is { } before)
            before.AddAfterSelf(child);
        else
            parent.AddFirst(child);
    }

    /// <summary>
    /// The kind of a group, from what it says and what its series say. Lines, points and radars without series are those with
    /// markers, and points those with lines, as Excel names the charts of a file that have none.
    /// </summary>
    /// <param name="leftOut">What it means that a series does not say whether it is smooth (see Chart.Says).</param>
    public static ChartKind KindOf(XElement group, bool leftOut = false) => KindOf(group, null, leftOut);

    /// <summary>
    /// The kind of a series: what its signs, its line and its bends make of that of its group. A group is called after its first series, and whether pies are drawn apart the first of them tells, of rings the last, the
    /// outermost (measured in Excel, series by series).
    /// </summary>
    public static ChartKind KindOf(XElement group, XElement? own, bool leftOut)
    {
        var grouping = Val(group, "grouping");
        var all = group.Elements(C + "ser").ToList();
        var one = own ?? all.FirstOrDefault();
        ChartKind Stacked(ChartKind plain, ChartKind stacked, ChartKind percent) => grouping switch { "stacked" => stacked, "percentStacked" => percent, _ => plain };
        // A line without any sign of its own shows markers unless the group says no.
        bool Markers() => one?.Element(C + "marker") is { } marker ? Val(marker, "symbol") != "none" : Flag(group, "marker", true);
        bool Exploded() => (Number(group.Name.LocalName == "doughnutChart" ? all.LastOrDefault() : all.FirstOrDefault(), "explosion") ?? 0) > 0;
        switch (group.Name.LocalName)
        {
            case "barChart":
                return Val(group, "barDir") == "bar" ? Stacked(ChartKind.Bar, ChartKind.BarStacked, ChartKind.BarPercent) : Stacked(ChartKind.Column, ChartKind.ColumnStacked, ChartKind.ColumnPercent);
            case "bar3DChart":
                return Val(group, "barDir") == "bar" ? Stacked(ChartKind.Bar3D, ChartKind.Bar3DStacked, ChartKind.Bar3DPercent)
                    : grouping == "standard" ? ChartKind.Column3DDeep : Stacked(ChartKind.Column3D, ChartKind.Column3DStacked, ChartKind.Column3DPercent);
            case "lineChart":
                return Markers() ? Stacked(ChartKind.LineMarkers, ChartKind.LineMarkersStacked, ChartKind.LineMarkersPercent) : Stacked(ChartKind.Line, ChartKind.LineStacked, ChartKind.LinePercent);
            case "line3DChart":
                return ChartKind.Line3D;
            case "areaChart":
                return Stacked(ChartKind.Area, ChartKind.AreaStacked, ChartKind.AreaPercent);
            case "area3DChart":
                return Stacked(ChartKind.Area3D, ChartKind.Area3DStacked, ChartKind.Area3DPercent);
            case "pieChart":
                return Exploded() ? ChartKind.PieExploded : ChartKind.Pie;
            case "pie3DChart":
                return Exploded() ? ChartKind.Pie3DExploded : ChartKind.Pie3D;
            case "ofPieChart":
                return Val(group, "ofPieType") == "bar" ? ChartKind.BarOfPie : ChartKind.PieOfPie;
            case "doughnutChart":
                return Exploded() ? ChartKind.DoughnutExploded : ChartKind.Doughnut;
            case "scatterChart" when one == null:
                return Val(group, "scatterStyle") is "smoothMarker" or "smooth" ? ChartKind.ScatterSmoothMarkers : ChartKind.ScatterLinesMarkers;
            case "scatterChart":
                var lines = one.Element(C + "spPr")?.Element(A + "ln")?.Element(A + "noFill") == null;
                var dots = Val(one.Element(C + "marker"), "symbol") != "none";
                return Flag(one, "smooth", leftOut && lines) ? dots ? ChartKind.ScatterSmoothMarkers : ChartKind.ScatterSmooth : !dots ? ChartKind.ScatterLines : lines ? ChartKind.ScatterLinesMarkers : ChartKind.Scatter;
            case "bubbleChart":
                return Flag(one, "bubble3D", false) ? ChartKind.Bubble3D : ChartKind.Bubble;
            case "radarChart":
                return Val(group, "radarStyle") == "filled" ? ChartKind.RadarFilled : (one == null ? Val(group, "radarStyle") == "marker" : Val(one.Element(C + "marker"), "symbol") is not "none") ? ChartKind.RadarMarkers : ChartKind.Radar;
            case "stockChart":
                return group.Element(C + "upDownBars") != null ? ChartKind.StockOpenHighLowClose : ChartKind.StockHighLowClose;
            case "surface3DChart":
                return Val(group, "wireframe") is "1" or "true" ? ChartKind.SurfaceWireframe : ChartKind.Surface;
            case "surfaceChart":
                return Val(group, "wireframe") is "1" or "true" ? ChartKind.ContourWireframe : ChartKind.Contour;
            default:
                return ChartKind.Other;
        }
    }
}
