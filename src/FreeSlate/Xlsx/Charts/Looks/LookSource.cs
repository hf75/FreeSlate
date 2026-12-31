using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Xlsx.Charts.Looks;

using static ChartXml;

/// <summary>How many places share the colors of a scheme at one time: the series, and the points of those whose points have a color each.</summary>
sealed class LookPlaces
{
    /// <summary>The bands of heights a surface has looks for.</summary>
    public const int Bands = 15;

    readonly Dictionary<int, int> points = [];

    public LookPlaces(XElement root)
    {
        foreach (var series in root.Descendants().Where(e => e.Name.LocalName == "ser" && GroupOf(e) != null))
        {
            var index = IndexOf(series);
            Series = Math.Max(Series, index + 1);
            points[index] = PointsOf(series);
        }
    }

    public int Series { get; }

    public bool Same(LookPlaces other) => Series == other.Series && points.Count == other.points.Count && points.All(p => other.points.TryGetValue(p.Key, out var count) && count == p.Value);

    public static int IndexOf(XElement element) => (int)(Number(element, "idx") ?? 0);

    /// <summary>The points of a series as the chart keeps its values, with the slice of a pie that stands for its second plot.</summary>
    public static int PointsOf(XElement series)
    {
        var counted = series.Elements().Where(e => e.Name.LocalName is "val" or "yVal" or "cat").SelectMany(e => e.Descendants(C + "ptCount")).Select(e => Editing.SheetSections.Number(e, "val") ?? 0).DefaultIfEmpty(0).Max();
        return (int)Math.Clamp(counted, 0, 1 << 20) + (counted > 0 && GroupOf(series)?.Name.LocalName == "ofPieChart" ? 1 : 0);
    }

    /// <summary>The group a piece of a series belongs to, or a series that is filtered out.</summary>
    public static XElement? GroupOf(XElement element) => element.Ancestors().FirstOrDefault(e => e.Name.Namespace == C && Groups.Contains(e.Name.LocalName));

    /// <summary>Whether the points of a series have a color each.</summary>
    public static bool Varies(XElement series) => GroupOf(series) is { } group && Flag(group, "varyColors", true) && (group.Name.LocalName is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart" || group.Elements(C + "ser").Count() < 2);

    /// <summary>The place of a piece, and how many there are.</summary>
    /// <param name="element">The piece.</param>
    /// <param name="alone">Whether a point counts by itself where the points of its series have a color each.</param>
    public (int Index, int Count) Of(XElement element, bool alone = true)
    {
        foreach (var piece in element.AncestorsAndSelf())
        {
            switch (piece.Name.LocalName)
            {
                case "dPt" or "dLbl" when alone && piece.Ancestors().First(e => e.Name.LocalName == "ser") is var series && Varies(series):
                    return (IndexOf(piece), points.GetValueOrDefault(IndexOf(series), IndexOf(piece) + 1));
                case "bandFmt":
                    return (IndexOf(piece), Bands);
                case "ser":
                    return (IndexOf(piece), Series);
            }
        }
        return (0, 1);
    }
}

/// <summary>What the pieces of a chart look like in one of the numbered styles and one scheme of colors.</summary>
/// <param name="theme">The theme of the workbook, whose fills and effects some styles use.</param>
/// <param name="style">The number of the style; 0 for a chart that has none, of which only the colors are told.</param>
/// <param name="scheme">The number of the scheme of colors.</param>
/// <param name="places">How many places share the colors.</param>
sealed class LookSource(Theme theme, int style, int scheme, LookPlaces places)
{
    public int Style => style;

    public int Scheme => scheme;

    public LookPlaces Places => places;

    /// <summary>What is told of the slide the chart is on, whose letters are larger; null for a chart on a sheet.</summary>
    public ChartHost? Host { get; init; }

    /// <summary>The pieces that belong to a series or a point, whose color they take.</summary>
    public static bool IsPlaced(string piece) => piece.StartsWith("dataPoint", StringComparison.Ordinal) || piece is "trendline" or "trendlineLabel" or "dataLabel";

    /// <summary>What a style is said to look like; of a chart without one the color of the places.</summary>
    string? Said(string piece) => style > 0 ? LookTable.Shape(piece, style) : piece switch
    {
        "dataPoint" or "dataPoint3D" => "ph",
        "dataPointLine" or "dataPointWireframe" => "ln(ph)",
        "dataPointMarker" => "auto - ph ln(ph)",
        _ => null,
    };

    /// <summary>The color a piece takes for that of its place. The box about a label has that of the series, its letters that of the point.</summary>
    XElement ColorOf(string piece, XElement element, bool letters = false)
    {
        if (!IsPlaced(piece))
            return LookColors.Alone(scheme);
        var (index, count) = places.Of(element, letters || piece != "dataLabel");
        return LookColors.At(scheme, index, count);
    }

    /// <summary>Puts a color in where a look has that of the place; what the look does to it follows what the color has itself.</summary>
    XElement? Colored(XElement? look, XElement color)
    {
        if (look == null)
            return null;
        var made = new XElement(look);
        foreach (var place in made.DescendantsAndSelf(A + "schemeClr").Where(e => (string?)e.Attribute("val") is "phClr" or "first").ToList())
        {
            var own = new XElement((string?)place.Attribute("val") == "first" ? LookColors.Alone(scheme) : color);
            own.Add(place.Elements());
            if (place == made)
                return own;
            place.ReplaceWith(own);
        }
        return made;
    }

    /// <summary>The look of a piece as the chart says it (c:spPr); null where nothing is said of it.</summary>
    public XElement? Shape(string piece, XElement element)
    {
        if (Said(piece) is not { } said)
            return null;
        var shape = LookWords.Shape(piece == "dataPointMarker" ? LookPart.MarkerLook(said) : said);
        var color = ColorOf(piece, element);
        var (effects, scene, form) = (shape.Effects, shape.Scene, shape.Form);
        if (shape.ThemeEffects > 0 && theme.EffectStyles.Count >= shape.ThemeEffects)
        {
            var themed = theme.EffectStyles[shape.ThemeEffects - 1];
            (effects, scene, form) = (themed.Element(A + "effectLst"), themed.Element(A + "scene3d"), themed.Element(A + "sp3d"));
        }
        var made = new XElement(C + "spPr", Colored(shape.ThemeFill > 0 ? theme.FillStyle(shape.ThemeFill) : shape.Fill, color), Colored(shape.Line, color), Colored(effects, color) ?? new XElement(A + "effectLst"), scene == null ? null : new XElement(scene),
            Colored(form, color));
        if (IsSolid(piece))
            Edge(made, Colored(shape.Edge, color));
        // Where nothing parts the bands of a surface, nothing is said of the line.
        if (piece == "dataPoint3D" && LookPlaces.GroupOf(element)?.Name.LocalName is "surfaceChart" or "surface3DChart" && made.Element(A + "ln") is { } line && line.Element(A + "noFill") != null)
            line.RemoveNodes();
        if (Host != null && piece == "chartArea")
            ChartHost.Clear(made, said, style);
        return made;
    }

    /// <summary>Whether a piece is drawn as a body in space, whose edges have the color of its line.</summary>
    public static bool IsSolid(string piece) => piece is "dataPoint3D" or "floor" or "wall";

    /// <summary>Gives a solid piece the edges its line says.</summary>
    static void Edge(XElement shape, XElement? own)
    {
        if (shape.Element(A + "sp3d") is not { } form)
            shape.Add(form = new XElement(A + "sp3d"));
        var line = shape.Element(A + "ln");
        var color = own ?? line?.Element(A + "solidFill")?.Elements().FirstOrDefault();
        form.SetAttributeValue("contourW", color == null ? null : (string?)line?.Attribute("w"));
        form.Elements(A + "contourClr").Remove();
        if (color == null)
            return;
        var edge = new XElement(A + "contourClr", new XElement(color));
        if (form.Elements().LastOrDefault(e => e.Name.LocalName is "bevelT" or "bevelB" or "extrusionClr") is { } before)
            before.AddAfterSelf(edge);
        else
            form.AddFirst(edge);
    }

    /// <summary>The letters of a piece (a:defRPr), whether they stand on their side and whether they are cut off at the end of their box; null for a piece without letters.</summary>
    public (XElement Letters, bool Upright, bool Clipped)? Letters(string piece, XElement element)
    {
        if (style == 0 || LookTable.Letters(piece, style) is not { } said)
            return null;
        var (letters, upright, clipped) = LookWords.Letters(said);
        // Those of the first Excel to have styles are set closer from 12 points on; those of the next say nothing of it.
        if (style >= 366)
            letters.SetAttributeValue("kern", null);
        return (Colored(ChartHost.Sized(Host, letters), ColorOf(piece, element, true))!, upright, clipped);
    }

    /// <summary>The sign at the points of a series: its name, null for the one Excel chooses, and its size.</summary>
    public (string? Symbol, string? Size) Marker(XElement element)
    {
        if (style == 0)
            return default;
        var (symbol, size) = LookPart.Marker(style);
        return (symbol == "turns" ? Turns[(LookPlaces.IndexOf(element.AncestorsAndSelf().First(e => e.Name.LocalName == "ser")) % Turns.Length + Turns.Length) % Turns.Length] : symbol, size);
    }

    /// <summary>The signs series have one after the other.</summary>
    static readonly string[] Turns = ["diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash"];

    /// <summary>The piece of a style an element of a chart is drawn as; null for one that has no look.</summary>
    public static string? PieceOf(XElement element) => element.Name.LocalName switch
    {
        "chartSpace" => "chartArea",
        "title" => element.Parent?.Name == C + "chart" ? "title" : "axisTitle",
        "dispUnitsLbl" => "axisTitle",
        "legend" or "legendEntry" => "legend",
        "plotArea" => element.Elements().Any(e => e.Name.LocalName is "pieChart" or "doughnutChart" or "ofPieChart" || e.Name.LocalName is "surfaceChart" or "surface3DChart" || e.Name.LocalName.EndsWith("3DChart", StringComparison.Ordinal)) ? "plotArea3D" : "plotArea",
        "catAx" or "dateAx" => "categoryAxis",
        "valAx" => IsAcross(element) ? "categoryAxis" : "valueAxis",
        "serAx" => "seriesAxis",
        "majorGridlines" => "gridlineMajor",
        "minorGridlines" => "gridlineMinor",
        "ser" or "dPt" or "bandFmt" => LookPlaces.GroupOf(element) is { } group ? OfSeries(group) : null,
        "marker" when element.Parent?.Name.LocalName is "ser" or "dPt" => "dataPointMarker",
        "dLbls" when element.Parent?.Name.LocalName == "ser" => "dataLabel",
        "dLbl" => "dataLabel",
        "leaderLines" => "leaderLine",
        "trendline" => "trendline",
        "trendlineLbl" => "trendlineLabel",
        "errBars" => "errorBar",
        "dropLines" => "dropLine",
        "hiLowLines" => "hiLoLine",
        "serLines" => "seriesLine",
        "upBars" => "upBar",
        "downBars" => "downBar",
        "dTable" => "dataTable",
        "floor" => "floor",
        "sideWall" or "backWall" => "wall",
        _ => null,
    };

    /// <summary>Whether an axis of values is that of the x values of points.</summary>
    public static bool IsAcross(XElement axis) =>
        axis.Parent?.Elements().Any(e => e.Name.LocalName is "catAx" or "dateAx") == false && axis.Parent.Elements().Any(g => g.Name.LocalName is "scatterChart" or "bubbleChart" && (string?)g.Elements(C + "axId").FirstOrDefault()?.Attribute("val") == Val(axis, "axId"));

    /// <summary>The piece the series of a group are drawn as.</summary>
    public static string OfSeries(XElement group) => group.Name.LocalName switch
    {
        "surfaceChart" or "surface3DChart" => Flag(group, "wireframe", false) ? "dataPointWireframe" : "dataPoint3D",
        "bar3DChart" or "area3DChart" or "pie3DChart" or "line3DChart" => "dataPoint3D",
        "lineChart" or "scatterChart" or "stockChart" => "dataPointLine",
        "radarChart" when Val(group, "radarStyle") != "filled" => "dataPointLine",
        _ => "dataPoint",
    };

    /// <summary>The order the pieces of an element stand in.</summary>
    public static string[] OrderOf(XElement element) => element.Name.LocalName switch
    {
        "chartSpace" => Space,
        "title" or "dispUnitsLbl" => Title,
        "legend" => ChartXml.Legend,
        "legendEntry" => ["idx", "delete", "txPr", "extLst"],
        "plotArea" => Chart.PlotOrder,
        "catAx" or "dateAx" or "valAx" or "serAx" => Axis,
        "ser" => ChartXml.Series,
        "dPt" => Point,
        "marker" => ChartXml.Marker,
        "dLbls" => Labels,
        "dLbl" => ["idx", "delete", "layout", "tx", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "extLst"],
        "trendline" => ["name", "spPr", "trendlineType", "order", "period", "forward", "backward", "intercept", "dispRSqr", "dispEq", "trendlineLbl", "extLst"],
        "trendlineLbl" => ["layout", "tx", "numFmt", "spPr", "txPr", "extLst"],
        "errBars" => ["errDir", "errBarType", "errValType", "noEndCap", "plus", "minus", "val", "spPr", "extLst"],
        "dTable" => ["showHorzBorder", "showVertBorder", "showOutline", "showKeys", "spPr", "txPr", "extLst"],
        "floor" or "sideWall" or "backWall" => ["thickness", "spPr", "pictureOptions", "extLst"],
        "bandFmt" => ["idx", "spPr"],
        _ => ["spPr"],
    };
}
