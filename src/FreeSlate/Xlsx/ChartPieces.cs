using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>The table of its values a chart draws beneath its categories.</summary>
public sealed record ChartTable
{
    /// <summary>Whether lines part the series, the categories, and whether one goes around the table.</summary>
    public bool HorizontalLines { get; init; } = true;
    public bool VerticalLines { get; init; } = true;
    public bool Outline { get; init; } = true;

    /// <summary>Whether the signs of the legend stand before the names of the series.</summary>
    public bool LegendKeys { get; init; } = true;
}

/// <summary>Which points of a pie the second plot beside it takes.</summary>
public enum PieSplitKind
{
    /// <summary>What Excel finds fit: about the last third of the points.</summary>
    Automatic,
    /// <summary>The last points, so many of them.</summary>
    Position,
    /// <summary>The points whose values lie below one given.</summary>
    Value,
    /// <summary>The points whose share of the whole lies below one given, in percent.</summary>
    Percent,
    /// <summary>Those one chooses (<see cref="ChartPoint.InSecondPlot"/>).</summary>
    Chosen,
}

/// <summary>How the points of a pie are shared with the second plot beside it.</summary>
/// <param name="Value">The number of the points, the value or the percentage; nothing for the other kinds.</param>
public sealed record PieSplit(PieSplitKind Kind, double Value = 0);

/// <summary>
/// The place of a piece of a chart where one put it there by hand, in parts of the chart's width and height from its corner:
/// 0.5 is the middle. Titles have no size of their own.
/// </summary>
public sealed record ChartPlace(double Left, double Top, double? Width = null, double? Height = null)
{
    /// <summary>For the plot area: whether the place is that of what the axes enclose, not of the axes' labels, too.</summary>
    public bool Inside { get; init; }
}

/// <summary>A wall or the floor of a chart in three dimensions.</summary>
public sealed class ChartWall
{
    static readonly string[] Pieces = ["thickness", "spPr", "pictureOptions", "extLst"];

    readonly Chart chart;
    readonly Func<XElement> element;

    internal ChartWall(Chart chart, Func<XElement> element)
    {
        this.chart = chart;
        this.element = element;
    }

    /// <summary>The fill and the line of the wall.</summary>
    public ShapeLook Look => new(element, "spPr", c => chart.Change(c), 9525, Pieces) { Home = chart.Home };

    /// <summary>How thick the wall is, in percent of the longest side of the plot: 0 to 100.</summary>
    public int Thickness
    {
        get => (int)(Number(element(), "thickness") ?? 0);
        set
        {
            if (value is < 0 or > 100)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A wall is 0 to 100 percent thick.");
            chart.Change(() => Set(element(), "thickness", value.ToString(CultureInfo.InvariantCulture), Pieces));
        }
    }
}

public sealed partial class Chart
{
    /// <summary>The part the pictures of fills belong to.</summary>
    internal (Shapes.IDrawingHome, string) Home() => (Sheet.Workbook, Part);

    // --- The table of values --------------------------------------------------------------------------------------------

    static readonly string[] TablePieces = ["showHorzBorder", "showVertBorder", "showOutline", "showKeys", "spPr", "txPr", "extLst"];

    XElement TableElement => Plot.Element(C + "dTable") ?? throw new InvalidOperationException("The chart has no table of its values.");

    /// <summary>The table of its values beneath the chart; null for none.</summary>
    public ChartTable? DataTable
    {
        get => Plot.Element(C + "dTable") is { } table
            ? new ChartTable { HorizontalLines = Says(table, "showHorzBorder"), VerticalLines = Says(table, "showVertBorder"), Outline = Says(table, "showOutline"), LegendKeys = Says(table, "showKeys") } : null;
        set
        {
            if (value != null && Groups is not [_, ..] || value != null && Groups.Any(g => g.Kind is >= ChartKind.Pie and <= ChartKind.RadarFilled or >= ChartKind.Surface))
                throw new InvalidOperationException($"A chart of the kind {Kind} has no table of its values.");
            Change("table of values", () =>
            {
                if (value is not { } asked)
                {
                    Plot.Elements(C + "dTable").Remove();
                    return;
                }
                if (Plot.Element(C + "dTable") is not { } table)
                    Put(Plot, table = Made(ChartMarkup.Table), PlotOrder);
                foreach (var (name, shown) in new[] { ("showHorzBorder", asked.HorizontalLines), ("showVertBorder", asked.VerticalLines), ("showOutline", asked.Outline), ("showKeys", asked.LegendKeys) })
                    Set(table, name, shown, TablePieces);
            });
        }
    }

    /// <summary>How the letters of the table of values look, and its lines.</summary>
    public ChartText DataTableText => new(() => TableElement, c => Change(c), TablePieces);

    public ShapeLook DataTableLook => new(() => TableElement, "spPr", c => Change(c), 9525, TablePieces) { Home = Home };

    /// <summary>The order the pieces of a plot area stand in.</summary>
    internal static readonly string[] PlotOrder = ["layout", .. ChartXml.Groups, "catAx", "dateAx", "valAx", "serAx", "dTable", "spPr", "extLst"];

    // --- Three dimensions -----------------------------------------------------------------------------------------------

    static readonly string[] ViewPieces = ["rotX", "hPercent", "rotY", "depthPercent", "rAngAx", "perspective", "extLst"];

    void Turned(string name, string? value)
    {
        if (Body.Element(C + "view3D") is not { } view)
            throw new InvalidOperationException("Only a chart in three dimensions can be turned.");
        Change(() => Set(view, name, value, ViewPieces));
    }

    static string Percent(int value, int least, int most, string what) =>
        value < least || value > most ? throw new ArgumentOutOfRangeException(nameof(value), value, $"{what} lies between {least} and {most}.") : value.ToString(CultureInfo.InvariantCulture);

    /// <summary>Whether the edges of a chart in three dimensions keep their right angles however it is turned: it has no perspective then.</summary>
    public bool RightAngleAxes { get => Says(Body.Element(C + "view3D"), "rAngAx"); set => Turned("rAngAx", value ? "1" : "0"); }

    /// <summary>How deep a chart in three dimensions is, in percent of the width of its base: 20 to 2000.</summary>
    public int DepthPercent { get => (int)(Number(Body.Element(C + "view3D"), "depthPercent") ?? 100); set => Turned("depthPercent", Percent(value, 20, 2000, "The depth of a chart")); }

    /// <summary>How high a chart in three dimensions is, in percent of the width of its base: 5 to 500. Null for what Excel finds fit.</summary>
    public int? HeightPercent { get => (int?)Number(Body.Element(C + "view3D"), "hPercent"); set => Turned("hPercent", value is { } high ? Percent(high, 5, 500, "The height of a chart") : null); }

    /// <summary>
    /// How near one stands to a chart in three dimensions whose edges do not keep their right angles, from 0 (far away) to 100.
    /// Excel keeps even numbers: 45 becomes 44.
    /// </summary>
    public int Perspective
    {
        get => (int)(Number(Body.Element(C + "view3D"), "perspective") ?? 30);
        set
        {
            if (value is < 0 or > 100)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The perspective of a chart lies between 0 and 100.");
            Turned("perspective", (value / 2 * 2).ToString(CultureInfo.InvariantCulture));
        }
    }

    ChartWall Wall(string name) => new(this, () => Body.Element(C + name) ?? throw new InvalidOperationException("Only a chart in three dimensions has walls."));

    /// <summary>The floor of a chart in three dimensions and its walls.</summary>
    public ChartWall Floor => Wall("floor");

    public ChartWall SideWall => Wall("sideWall");

    public ChartWall BackWall => Wall("backWall");

    // --- Places ---------------------------------------------------------------------------------------------------------

    /// <summary>The place a piece was put at by hand; null for one the chart lays out itself.</summary>
    internal static ChartPlace? PlaceOf(XElement? piece)
    {
        if (piece?.Element(C + "layout")?.Element(C + "manualLayout") is not { } layout || Val(layout, "xMode") != "edge" || Val(layout, "yMode") != "edge")
            return null;
        var (left, top) = (Number(layout, "x") ?? 0, Number(layout, "y") ?? 0);
        // A width may be told by the far edge.
        double? Size(string name, double from) => Number(layout, name) is { } size ? Val(layout, name + "Mode") == "edge" ? size - from : size : null;
        return new ChartPlace(left, top, Size("w", left), Size("h", top)) { Inside = Val(layout, "layoutTarget") == "inner" };
    }

    /// <summary>Puts a piece at a place, or where the chart lays it out.</summary>
    internal static void SetPlace(XElement piece, ChartPlace? place, string[] order)
    {
        if (place is not { } at)
        {
            if (piece.Element(C + "layout") is { } layout)
                layout.RemoveNodes();
            return;
        }
        XElement Said(string name, string value) => new(C + name, new XAttribute("val", value));
        Put(piece, new XElement(C + "layout", new XElement(C + "manualLayout", at.Inside ? Said("layoutTarget", "inner") : null, Said("xMode", "edge"), Said("yMode", "edge"), Said("x", ChartXml.Text(at.Left)), Said("y", ChartXml.Text(at.Top)),
            at.Width is { } width ? Said("w", ChartXml.Text(width)) : null, at.Height is { } height ? Said("h", ChartXml.Text(height)) : null)), order);
    }

    internal static ChartPlace? Checked(ChartPlace? place, bool sized)
    {
        static bool Out(double? value) => value is { } given && !(given is >= 0 and <= 1);
        if (place != null && (Out(place.Left) || Out(place.Top) || Out(place.Width) || Out(place.Height)))
            throw new ArgumentOutOfRangeException(nameof(place), place, "A place in a chart is given in parts of its width and height, from 0 to 1.");
        return sized || place == null ? place : place with { Width = null, Height = null, Inside = false };
    }

    /// <summary>Where the area the series are drawn in stands; null where the chart lays it out itself.</summary>
    public ChartPlace? PlotPlace { get => PlaceOf(Plot); set => Change("place for its plot area", () => SetPlace(Plot, Checked(value, true), PlotOrder)); }

    /// <summary>Where the legend stands; null where the chart lays it out itself.</summary>
    public ChartPlace? LegendPlace { get => PlaceOf(Body.Element(C + "legend")); set => Change("place for its legend", () => SetPlace(LegendElement, Checked(value, true) is { } at ? at with { Inside = false } : null, ChartXml.Legend)); }

    /// <summary>Where the title begins; null where the chart lays it out itself.</summary>
    public ChartPlace? TitlePlace
    {
        get => PlaceOf(Body.Element(C + "title"));
        set
        {
            Classic("place for its title");
            ChangeTitle(() => SetPlace(TitleElement, Checked(value, false), ChartXml.Title));
        }
    }

    /// <summary>How the letters of one entry of the legend look, which has those of the legend until it says some of its own.</summary>
    internal ChartText LegendEntryText(int index)
    {
        XElement? Own() => LegendElement.Elements(C + "legendEntry").FirstOrDefault(e => Number(e, "idx") == index);
        return new(() => Own() is { } own && own.Element(C + "txPr") != null ? own : LegendElement, c => Change(() =>
        {
            var legend = LegendElement;
            if (Own() == null)
            {
                var made = new XElement(C + "legendEntry", new XElement(C + "idx", new XAttribute("val", index.ToString(CultureInfo.InvariantCulture))));
                if (legend.Elements(C + "legendEntry").LastOrDefault(e => Number(e, "idx") < index) is { } before)
                    before.AddAfterSelf(made);
                else if (legend.Elements(C + "legendEntry").FirstOrDefault() is { } after)
                    after.AddBeforeSelf(made);
                else
                    Put(legend, made, ChartXml.Legend);
            }
            if (Own()!.Element(C + "txPr") == null)
                Own()!.Add(legend.Element(C + "txPr") is { } usual ? new XElement(usual) : new XElement(C + "txPr", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"),
                    new XElement(A + "p", new XElement(A + "pPr", new XElement(A + "defRPr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))));
            c();
        }), ["idx", "delete", "txPr", "extLst"]);
    }

    /// <summary>The entries the legend leaves out, by their places from 0 in what it would show: the series, or the points of one whose colors vary, after them the trend lines.</summary>
    public IReadOnlyList<int> HiddenLegendEntries
    {
        get => [.. (Body.Element(C + "legend")?.Elements(C + "legendEntry") ?? []).Where(e => Flag(e, "delete", false)).Select(e => (int)(Number(e, "idx") ?? 0)).Order()];
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Any(i => i < 0))
                throw new ArgumentOutOfRangeException(nameof(value), "The entries of a legend are counted from 0.");
            Change("legend whose entries can be left out", () =>
            {
                var legend = LegendElement;
                // Entries of a look of their own stay.
                legend.Elements(C + "legendEntry").Where(e => Flag(e, "delete", false)).ToList().ForEach(e => e.Remove());
                foreach (var index in value.Distinct().Order())
                {
                    legend.Elements(C + "legendEntry").Where(e => Number(e, "idx") == index).ToList().ForEach(e => e.Remove());
                    var made = new XElement(C + "legendEntry", new XElement(C + "idx", new XAttribute("val", index.ToString(CultureInfo.InvariantCulture))), new XElement(C + "delete", new XAttribute("val", "1")));
                    if (legend.Elements(C + "legendEntry").LastOrDefault(e => Number(e, "idx") < index) is { } before)
                        before.AddAfterSelf(made);
                    else if (legend.Elements(C + "legendEntry").FirstOrDefault() is { } after)
                        after.AddBeforeSelf(made);
                    else
                        Put(legend, made, ChartXml.Legend);
                }
            });
        }
    }
}

// Lines and bars between the values: to a kind that has none of them asking for some does nothing, as in Excel.
public sealed partial class ChartGroup
{
    void Only(string setting, params string[] kinds)
    {
        if (!kinds.Contains(element.Name.LocalName))
            throw new InvalidOperationException($"A chart of the kind {Kind} has no {setting}.");
    }

    void Have(string name, bool shown, string markup, params string[] kinds)
    {
        if (shown == (element.Element(C + name) != null) || !kinds.Contains(element.Name.LocalName))
            return;
        chart.Change(() =>
        {
            if (shown)
                Put(element, chart.Made(markup), Group);
            else
                element.Elements(C + name).Remove();
        });
    }

    ShapeLook LookOf(Func<XElement?> piece, string missing, params string[] order) =>
        new(() => piece() ?? throw new InvalidOperationException($"The chart has no {missing}."), "spPr", c => chart.Change(c), 9525, order.Length > 0 ? order : ["spPr"]) { Home = chart.Home };

    /// <summary>Whether bars join the first line of a chart with its last at each category: light ones where it ends higher, dark ones where it ends lower.</summary>
    public bool UpDownBars
    {
        get => element.Element(C + "upDownBars") != null;
        set => Have("upDownBars", value, chart.Said("gap") is { } room ? ChartMarkup.BarsBetween.Replace("<c:gapWidth val=\"150\"/>", $"<c:gapWidth val=\"{room}\"/>", StringComparison.Ordinal) : ChartMarkup.BarsBetween, "lineChart", "stockChart");
    }

    public ShapeLook UpBarLook => LookOf(() => element.Element(C + "upDownBars")?.Element(C + "upBars"), "bars between its lines");

    public ShapeLook DownBarLook => LookOf(() => element.Element(C + "upDownBars")?.Element(C + "downBars"), "bars between its lines");

    /// <summary>Whether lines join the highest value of each category with the lowest.</summary>
    public bool HighLowLines
    {
        get => element.Element(C + "hiLowLines") != null;
        set => Have("hiLowLines", value, ChartMarkup.Gridlines("hiLowLines", 75), "lineChart", "stockChart");
    }

    public ShapeLook HighLowLineLook => LookOf(() => element.Element(C + "hiLowLines"), "lines between its highest and lowest values");

    /// <summary>Whether lines fall from the highest value of each category to its axis.</summary>
    public bool DropLines
    {
        get => element.Element(C + "dropLines") != null;
        set => Have("dropLines", value, ChartMarkup.Gridlines("dropLines", 35), "lineChart", "line3DChart", "areaChart", "area3DChart", "stockChart");
    }

    public ShapeLook DropLineLook => LookOf(() => element.Element(C + "dropLines"), "lines down to its axis");

    /// <summary>Whether lines join the parts of a series in stacked columns, or a pie with the plot beside it.</summary>
    public bool SeriesLines
    {
        get => element.Element(C + "serLines") != null;
        set
        {
            if (!value || element.Name.LocalName != "barChart" || Val(element, "grouping") is "stacked" or "percentStacked")
                Have("serLines", value, ChartMarkup.Gridlines("serLines", 35), "barChart", "ofPieChart");
        }
    }

    public ShapeLook SeriesLineLook => LookOf(() => element.Element(C + "serLines"), "lines between the parts of its series");

    /// <summary>The room between the series of a chart in three dimensions behind one another, in percent of their depth: 0 to 500.</summary>
    public int? GapDepth { get => Whole("gapDepth"); set => Change("gapDepth", value, 0, 500, "bar3DChart", "line3DChart", "area3DChart"); }

    // --- A pie with a second plot ---------------------------------------------------------------------------------------

    static readonly string?[] Splits = ["auto", "pos", "val", "percent", "cust"];

    /// <summary>Which points of the pie stand in the plot beside it.</summary>
    public PieSplit Split
    {
        get => new((PieSplitKind)Math.Max(0, Array.IndexOf(Splits, Val(element, "splitType"))), Number(element, "splitPos") ?? 0);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Only("second plot", "ofPieChart");
            if (!double.IsFinite(value.Value) || value.Kind == PieSplitKind.Percent && value.Value is < 0 or > 100)
                throw new ArgumentOutOfRangeException(nameof(value), value.Value, "The points of a second plot are told by a number, a value or 0 to 100 percent.");
            chart.Change(() =>
            {
                if (value.Kind == PieSplitKind.Chosen)
                {
                    Choose(element);
                    return;
                }
                Set(element, "splitType", Splits[(int)value.Kind], Group);
                Set(element, "splitPos", value.Kind == PieSplitKind.Automatic ? null : Charts.ChartXml.Text(value.Value), Group);
                element.Elements(C + "custSplit").Remove();
            });
        }
    }

    /// <summary>Has the points of the second plot chosen by hand: those to begin with that a rule put there before. The list of them.</summary>
    internal static XElement Choose(XElement group)
    {
        if (Val(group, "splitType") == "cust")
            return Editing.SheetSections.Child(group, "custSplit", Group);
        var before = Second(group);
        Set(group, "splitType", "cust", Group);
        Set(group, "splitPos", null, Group);
        var chosen = Editing.SheetSections.Child(group, "custSplit", Group);
        chosen.ReplaceNodes(before.Select(point => new XElement(C + "secondPiePt", new XAttribute("val", point.ToString(CultureInfo.InvariantCulture)))));
        return chosen;
    }

    /// <summary>
    /// The points of a pie the second plot takes by a rule: so many of the last as are given, those of small values, or, left to
    /// Excel, the last third of them, rounded up (measured: 1 of 3, 2 of 4 to 6, 3 of 7, 5 of 15, 7 of 20).
    /// </summary>
    internal static List<int> Second(XElement group)
    {
        var kept = group.Element(C + "ser")?.Element(C + "val")?.Descendants().FirstOrDefault(e => e.Name.LocalName is "numCache" or "numLit");
        var count = (int)Math.Min(Number(kept, "ptCount") ?? 0, 1 << 12);
        var values = new double[count];
        foreach (var point in kept?.Elements(C + "pt") ?? [])
        {
            if (Editing.SheetSections.Number(point, "idx") is { } index && index >= 0 && index < count && double.TryParse(point.Element(C + "v")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                values[(int)index] = Math.Abs(value);
        }
        var (limit, whole) = (Number(group, "splitPos"), values.Sum());
        return [.. Enumerable.Range(0, count).Where(i => Val(group, "splitType") switch
        {
            "val" => values[i] < (limit ?? 0),
            "percent" => whole > 0 && values[i] / whole * 100 < (limit ?? 0),
            _ => i >= count - Math.Clamp(limit ?? Math.Ceiling(count / 3.0), 0, count),
        })];
    }

    /// <summary>The size of the second plot, in percent of the pie's: 5 to 200.</summary>
    public int? SecondPlotSize { get => Whole("secondPieSize"); set => Change("secondPieSize", value, 5, 200, "ofPieChart"); }

    internal XElement Element => element;

    // --- Bubbles --------------------------------------------------------------------------------------------------------

    /// <summary>Whether the size of a bubble is its width, not its area.</summary>
    public bool SizesAreWidths
    {
        get => Val(element, "sizeRepresents") == "w";
        set
        {
            Only("sizes", "bubbleChart");
            chart.Change(() => Set(element, "sizeRepresents", value ? "w" : null, Group));
        }
    }

    /// <summary>Whether bubbles of negative sizes are drawn.</summary>
    public bool ShowsNegativeBubbles
    {
        get => element.Name.LocalName == "bubbleChart" && chart.Says(element, "showNegBubbles");
        set
        {
            Only("sizes", "bubbleChart");
            chart.Change(() => Set(element, "showNegBubbles", value, Group));
        }
    }
}
