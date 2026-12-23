using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using static Charts.ExtendedXml;

/// <summary>How a histogram and a Pareto chart form the intervals they count values in.</summary>
public enum BinKind
{
    /// <summary>As wide as fits the number of the values and how far they spread.</summary>
    Automatic,
    /// <summary>None: the values of each category are added up.</summary>
    Categories,
    /// <summary>Intervals of a width given.</summary>
    Width,
    /// <summary>A number of intervals given.</summary>
    Count,
}

/// <summary>The intervals of a histogram or a Pareto chart.</summary>
/// <param name="Value">The width of the intervals, or their number.</param>
public sealed record ChartBins(BinKind Kind, double Value = 0)
{
    /// <summary>The bound above which all values share the last interval: null for none, NaN for one that fits the values.</summary>
    public double? Overflow { get; init; }

    /// <summary>The bound up to which all values share the first interval: null for none, NaN for one that fits the values.</summary>
    public double? Underflow { get; init; }
}

/// <summary>What a series of a box chart shows beside its boxes, and how it finds their ends.</summary>
public sealed record BoxDetails
{
    /// <summary>Whether a line joins the means of the series' boxes.</summary>
    public bool MeanLine { get; init; }

    /// <summary>Whether a cross marks the mean of each box.</summary>
    public bool MeanMarkers { get; init; } = true;

    /// <summary>Whether the values between the ends of the lines at the boxes are drawn as points.</summary>
    public bool InnerPoints { get; init; }

    /// <summary>Whether values far off are drawn as points; else the lines at the boxes reach to them.</summary>
    public bool Outliers { get; init; } = true;

    /// <summary>Whether the median counts to both halves of an odd number of values where their quartiles are found.</summary>
    public bool InclusiveMedian { get; init; }
}

/// <summary>How a treemap names its groups.</summary>
public enum ParentLabels
{
    None,
    /// <summary>In a band above their parts.</summary>
    Banner,
    /// <summary>Over the first of their parts.</summary>
    Overlapping,
}

/// <summary>What a map shows of the world.</summary>
public enum MapArea
{
    /// <summary>What Excel finds fit for the places.</summary>
    Automatic,
    /// <summary>The places with values alone.</summary>
    DataOnly,
    PostalCode,
    County,
    State,
    /// <summary>The country the places lie in.</summary>
    Country,
    /// <summary>All countries places lie in.</summary>
    Countries,
    World,
}

/// <summary>How a map lays the globe flat.</summary>
public enum MapProjection
{
    Automatic,
    Mercator,
    Miller,
    Albers,
    Robinson,
}

/// <summary>Which places a map writes their names on.</summary>
public enum MapNames
{
    None,
    /// <summary>Those with room for them.</summary>
    BestFit,
    All,
}

/// <summary>What a map shows and how.</summary>
public sealed record MapDetails
{
    public MapArea Area { get; init; }

    public MapProjection Projection { get; init; }

    public MapNames Names { get; init; }
}

/// <summary>What the place of a color among a map's values is given by.</summary>
public enum MapStop
{
    /// <summary>The least value or the greatest; for the color between them the middle.</summary>
    Extreme,
    Number,
    /// <summary>A part of the way from the least value to the greatest, in percent.</summary>
    Percent,
}

/// <summary>A color a map gives its values from a place on.</summary>
/// <param name="Color">Null for the one the chart's style gives.</param>
public sealed record MapColor(StyleColor? Color = null, MapStop Stop = MapStop.Extreme, double Value = 0);

/// <summary>The colors a map gives its values, those between with a mixture: of two, or of three with one for the middle.</summary>
public sealed record MapColors(MapColor Minimum, MapColor Maximum)
{
    public MapColor? Middle { get; init; }
}

public sealed partial class ChartGroup
{
    bool Extended => chart.Extended;

    /// <summary>The axis whose places the columns of a newer kind stand in.</summary>
    XElement? Places => chart.Plot.Elements(Cx + "axis").Select(a => a.Element(Cx + "catScaling")).FirstOrDefault(s => s != null);

    int? ExtendedGap
    {
        get => ExtendedXml.Number(Places, "gapWidth") is { } gap && double.IsFinite(gap) ? (int)Math.Round(Math.Clamp(gap, 0, 5) * 100) : null;
        set
        {
            if (Places == null)
                throw new InvalidOperationException($"A chart of the kind {Kind} has no such setting.");
            if (value is < 0 or > 500)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The setting lies between 0 and 500.");
            chart.Change(() => Places!.SetAttributeValue("gapWidth", value is { } percent ? ExtendedXml.Text(percent / 100d) : null));
        }
    }

    void Only(params ChartKind[] kinds)
    {
        if (!kinds.Contains(Kind))
            throw new InvalidOperationException($"A chart of the kind {Kind} has no such setting.");
    }

    /// <summary>
    /// The intervals in which a histogram or a Pareto chart counts its values; null for other kinds. A Pareto chart of values
    /// with names adds up the values of each name to begin with.
    /// </summary>
    public ChartBins? Bins
    {
        get
        {
            if (Kind is not (ChartKind.Histogram or ChartKind.Pareto) || SeriesOf(element).FirstOrDefault()?.Element(Cx + "layoutPr") is not { } layout)
                return null;
            if (layout.Element(Cx + "binning") is not { } binning)
                return new ChartBins(layout.Element(Cx + "aggregation") != null ? BinKind.Categories : BinKind.Automatic);
            static double? Bound(XElement binning, string name) => (string?)binning.Attribute(name) switch { null => null, "auto" => double.NaN, _ => ExtendedXml.Number(binning, name) };
            static double Said(XElement? element) => element == null ? 0 : ExtendedXml.Number(element, "val") ?? (double.TryParse(element.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0);
            var (width, count) = (binning.Element(Cx + "binSize"), binning.Element(Cx + "binCount"));
            return new ChartBins(width != null ? BinKind.Width : count != null ? BinKind.Count : BinKind.Automatic, Said(width ?? count)) { Overflow = Bound(binning, "overflow"), Underflow = Bound(binning, "underflow") };
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Only(ChartKind.Histogram, ChartKind.Pareto);
            if (value.Kind == BinKind.Width && !(value.Value > 0 && double.IsFinite(value.Value)))
                throw new ArgumentOutOfRangeException(nameof(value), value.Value, "The width of the intervals is a number above 0.");
            if (value.Kind == BinKind.Count && !(value.Value >= 1 && value.Value <= 32000))
                throw new ArgumentOutOfRangeException(nameof(value), value.Value, "There are 1 to 32000 intervals.");
            if (value is { Overflow: { } over, Underflow: { } under } && over <= under)
                throw new ArgumentException("The bound for the last interval lies above the one for the first.", nameof(value));
            chart.Change(() =>
            {
                foreach (var series in SeriesOf(element))
                {
                    var layout = SheetSections.Child(series, "layoutPr", ExtendedXml.Series);
                    if (value.Kind == BinKind.Categories)
                    {
                        layout.Elements(Cx + "binning").Remove();
                        SheetSections.Child(layout, "aggregation", Layout);
                        continue;
                    }
                    layout.Elements(Cx + "aggregation").Remove();
                    var binning = SheetSections.Child(layout, "binning", Layout);
                    if (binning.Attribute("intervalClosed") == null)
                        binning.SetAttributeValue("intervalClosed", "r");
                    static string? Bound(double? bound) => bound is not { } at ? null : double.IsNaN(at) ? "auto" : ExtendedXml.Text(at);
                    binning.SetAttributeValue("underflow", Bound(value.Underflow));
                    binning.SetAttributeValue("overflow", Bound(value.Overflow));
                    binning.RemoveNodes();
                    if (value.Kind != BinKind.Automatic)
                        binning.Add(new XElement(Cx + (value.Kind == BinKind.Width ? "binSize" : "binCount"), new XAttribute("val", ExtendedXml.Text(value.Kind == BinKind.Width ? value.Value : Math.Round(value.Value)))));
                }
            });
        }
    }

    /// <summary>Whether lines join the columns of a waterfall, the end of each with the beginning of the next.</summary>
    public bool ConnectorLines
    {
        get => Kind == ChartKind.Waterfall && SheetSections.Flag(SeriesOf(element).FirstOrDefault()?.Element(Cx + "layoutPr")?.Element(Cx + "visibility"), "connectorLines", true);
        set
        {
            Only(ChartKind.Waterfall);
            chart.Change(() =>
            {
                foreach (var series in SeriesOf(element))
                    ExtendedXml.Set(SheetSections.Child(series, "layoutPr", ExtendedXml.Series), "visibility", "connectorLines", value ? "1" : "0", Layout);
            });
        }
    }
}

public sealed partial class ChartSeries
{
    XElement? LayoutPr => Element.Element(Cx + "layoutPr");

    /// <summary>Changes how a series of a newer kind is laid out, where it is of the kind that has the setting.</summary>
    void Lay(ChartKind kind, Action<XElement> change)
    {
        if (chart.Kind != kind)
            throw new InvalidOperationException($"A chart of the kind {chart.Kind} has no such setting.");
        chart.Change(() => change(SheetSections.Child(Element, "layoutPr", ExtendedXml.Series)));
    }

    /// <summary>What a series of a box chart shows beside its boxes; null for series of other kinds.</summary>
    public BoxDetails? Box
    {
        get
        {
            if (chart.Kind != ChartKind.BoxWhisker)
                return null;
            var shown = LayoutPr?.Element(Cx + "visibility");
            return new BoxDetails
            {
                MeanLine = SheetSections.Flag(shown, "meanLine", false), MeanMarkers = SheetSections.Flag(shown, "meanMarker", false), InnerPoints = SheetSections.Flag(shown, "nonoutliers", false),
                Outliers = SheetSections.Flag(shown, "outliers", false), InclusiveMedian = (string?)LayoutPr?.Element(Cx + "statistics")?.Attribute("quartileMethod") == "inclusive",
            };
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Lay(ChartKind.BoxWhisker, layout =>
            {
                var shown = SheetSections.Child(layout, "visibility", Layout);
                foreach (var (name, on) in new[] { ("meanLine", value.MeanLine), ("meanMarker", value.MeanMarkers), ("nonoutliers", value.InnerPoints), ("outliers", value.Outliers) })
                    shown.SetAttributeValue(name, on ? "1" : "0");
                ExtendedXml.Set(layout, "statistics", "quartileMethod", value.InclusiveMedian ? "inclusive" : "exclusive", Layout);
            });
        }
    }

    static readonly string[] Parents = ["none", "banner", "overlapping"];

    /// <summary>How a treemap names its groups; null for other kinds.</summary>
    public ParentLabels? ParentLabels
    {
        get => chart.Kind == ChartKind.Treemap ? (ParentLabels)Math.Max(0, Array.IndexOf(Parents, (string?)LayoutPr?.Element(Cx + "parentLabelLayout")?.Attribute("val"))) : null;
        set => Lay(ChartKind.Treemap, layout => ExtendedXml.Set(layout, "parentLabelLayout", "val", Parents[(int)(value ?? FreeSlate.Xlsx.ParentLabels.None)], Layout));
    }

    static readonly string?[] Areas = [null, "dataOnly", "postalCode", "county", "state", "countryRegion", "countryRegionList", "world"];
    static readonly string?[] Projections = [null, "mercator", "miller", "albers", "robinson"];
    static readonly string[] Names = ["none", "bestFitOnly", "showAll"];

    /// <summary>What a map shows and how; null for other kinds.</summary>
    public MapDetails? Map
    {
        get
        {
            if (chart.Kind != ChartKind.RegionMap)
                return null;
            var geography = LayoutPr?.Element(Cx + "geography");
            return new MapDetails
            {
                Area = (MapArea)Math.Max(0, Array.IndexOf(Areas, (string?)geography?.Attribute("viewedRegionType"))), Projection = (MapProjection)Math.Max(0, Array.IndexOf(Projections, (string?)geography?.Attribute("projectionType"))),
                Names = (MapNames)Math.Max(0, Array.IndexOf(Names, (string?)LayoutPr?.Element(Cx + "regionLabelLayout")?.Attribute("val"))),
            };
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Lay(ChartKind.RegionMap, layout =>
            {
                ExtendedXml.Set(layout, "regionLabelLayout", "val", Names[(int)value.Names], Layout);
                var geography = SheetSections.Child(layout, "geography", Layout);
                geography.SetAttributeValue("projectionType", Projections[(int)value.Projection]);
                geography.SetAttributeValue("viewedRegionType", Areas[(int)value.Area]);
            });
        }
    }

    // What a color stands for in a file. Excel names the places minPosition, midPosition and maxPosition (measured), the
    // description of the format min, mid and max: both are read.
    static readonly string[] Ends = ["min", "mid", "max"];
    static readonly string[] Scale = ["minColor", "midColor", "maxColor", "minPosition", "midPosition", "maxPosition"];

    /// <summary>
    /// The colors a map gives the numbers it shows; null where the chart's style chooses them, and for other kinds. Two colors
    /// to begin with; a third one in the middle makes them part there.
    /// </summary>
    public MapColors? MapColors
    {
        get
        {
            var (colors, places) = (Element.Element(Cx + "valueColors"), Element.Element(Cx + "valueColorPositions"));
            if (chart.Kind != ChartKind.RegionMap || colors == null && places == null)
                return null;
            MapColor Read(string end)
            {
                var place = places?.Element(Cx + (end + "Position")) ?? places?.Element(Cx + end);
                var stop = place?.Element(Cx + "number") != null ? MapStop.Number : place?.Element(Cx + "percent") != null ? MapStop.Percent : MapStop.Extreme;
                return new MapColor(colors?.Element(Cx + (end + "Color")) is { } color ? ShapeColors.Read(color) : null, stop, ExtendedXml.Number(place?.Elements().FirstOrDefault(), "val") ?? 0);
            }
            var three = ExtendedXml.Number(places, "count") == 3 || colors?.Element(Cx + "midColor") != null;
            return new MapColors(Read("min"), Read("max")) { Middle = three ? Read("mid") : null };
        }
        set
        {
            if (chart.Kind != ChartKind.RegionMap)
                throw new InvalidOperationException($"A chart of the kind {chart.Kind} has no such setting.");
            MapColor?[] given = [value?.Minimum, value?.Middle, value?.Maximum];
            if (given.Any(g => g != null && !double.IsFinite(g.Value)))
                throw new ArgumentException("The place of a color is a number.", nameof(value));
            chart.Change(() =>
            {
                Element.Elements(Cx + "valueColors").Remove();
                Element.Elements(Cx + "valueColorPositions").Remove();
                if (value == null)
                    return;
                for (var i = 0; i < Ends.Length; i++)
                {
                    if (given[i]?.Color is { } color)
                        ExtendedXml.Put(SheetSections.Child(Element, "valueColors", ExtendedXml.Series), new XElement(Cx + (Ends[i] + "Color"), ShapeColors.Color(color)), Scale);
                }
                var places = SheetSections.Child(Element, "valueColorPositions", ExtendedXml.Series);
                places.SetAttributeValue("count", value.Middle != null ? "3" : null);
                for (var i = 0; i < Ends.Length; i++)
                {
                    if (given[i] is { Stop: not MapStop.Extreme } at)
                        ExtendedXml.Put(places, new XElement(Cx + (Ends[i] + "Position"), new XElement(Cx + (at.Stop == MapStop.Number ? "number" : "percent"), new XAttribute("val", ExtendedXml.Text(at.Value)))), Scale);
                }
                if (!places.HasElements && !places.HasAttributes)
                    places.Remove();
            });
        }
    }
}

public sealed partial class ChartPoint
{
    /// <summary>Whether a column of a waterfall is a total: it begins at zero, not where the one before ends.</summary>
    public bool IsTotal
    {
        get => series.Extended && series.Element.Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.Elements(Cx + "idx").Any(i => ExtendedXml.Number(i, "val") == Index) == true;
        set
        {
            if (chart.Kind != ChartKind.Waterfall)
                throw new InvalidOperationException("Only a waterfall has totals.");
            if (value == IsTotal)
                return;
            chart.Change(() =>
            {
                var layout = SheetSections.Child(series.Element, "layoutPr", ExtendedXml.Series);
                // Excel says of the lines between the columns, too, that they are there, once a total is set (measured).
                if (layout.Element(Cx + "visibility") == null)
                    Put(layout, new XElement(Cx + "visibility", new XAttribute("connectorLines", "1")), Layout);
                var totals = SheetSections.Child(layout, "subtotals", Layout);
                totals.Elements(Cx + "idx").Where(i => ExtendedXml.Number(i, "val") == Index).Remove();
                if (!value)
                    return;
                var made = new XElement(Cx + "idx", new XAttribute("val", Index.ToString(CultureInfo.InvariantCulture)));
                if (totals.Elements(Cx + "idx").FirstOrDefault(i => ExtendedXml.Number(i, "val") > Index) is { } after)
                    after.AddBeforeSelf(made);
                else
                    totals.Add(made);
            });
        }
    }
}
