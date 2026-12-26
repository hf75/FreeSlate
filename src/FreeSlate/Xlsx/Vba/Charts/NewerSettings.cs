using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

// The settings of the kinds of charts Excel 2016 brought: histograms, boxes, treemaps, waterfalls, maps.
partial class ChartGroupObject
{
    /// <summary>
    /// The intervals of histograms and Pareto charts. Width, number and bounds are told as they are drawn, also where nobody set them. Excel takes a width, a number or a bound only with a window its user
    /// sees and says nothing without one (measured); here they are set as its description says.
    /// </summary>
    static void DescribeBins(VbaTypeBuilder<ChartGroupObject> t)
    {
        t.Property("BinsType As XlBinsType", o => o.Bins.Kind switch { BinKind.Categories => 1, BinKind.Width => 3, BinKind.Count => 4, _ => 0 }, (o, value) => o.Bins = value.ToInt32() switch
        {
            0 => new ChartBins(BinKind.Automatic) { Overflow = o.Bins.Overflow, Underflow = o.Bins.Underflow },
            1 => new ChartBins(BinKind.Categories),
            3 => o.Bins with { Kind = BinKind.Width, Value = o.Drawn.Width },
            4 => o.Bins with { Kind = BinKind.Count, Value = Math.Max(1, o.Drawn.Count - (o.Bins.Overflow != null ? 1 : 0) - (o.Bins.Underflow != null ? 1 : 0)) },
            _ => throw ExcelErrors.Invalid(),
        });
        t.Property("BinWidthValue As Double", o => o.Drawn.Width, (o, value) => o.Bins = value.ToDouble() is > 0 and var width ? o.Bins with { Kind = BinKind.Width, Value = width } : throw ExcelErrors.Invalid());
        t.Property("BinsCountValue As Long", o => o.Drawn.Count, (o, value) => o.Bins = value.ToInt32() is >= 1 and var count ? o.Bins with { Kind = BinKind.Count, Value = Math.Min(count, 32000) } : throw ExcelErrors.Invalid());
        Bound("Overflow", b => b.Overflow, (b, at) => b with { Overflow = at }, b => b.Overflow);
        Bound("Underflow", b => b.Underflow, (b, at) => b with { Underflow = at }, b => b.Underflow);

        void Bound(string name, Func<ChartBins, double?> read, Func<ChartBins, double?, ChartBins> with, Func<(double Overflow, double Underflow), double> usual)
        {
            t.Property($"Bins{name}Enabled As Boolean", o => read(o.Bins) != null, (o, value) => o.Bins = with(o.Bins, value.ToBoolean() ? read(o.Bins) ?? double.NaN : null));
            t.Property($"Bins{name}Value As Double", o => read(o.Bins) is { } said && !double.IsNaN(said) ? said : o.Bins.Kind == BinKind.Categories ? 0 : usual(Binning.Bounds(o.Numbers)), (o, value) => o.Bins = with(o.Bins, value.ToDouble()));
        }
    }

    ChartBins Bins
    {
        get => NewerSettings.Of(Chart, ChartKind.Histogram, ChartKind.Pareto) is { } ? Group.Bins ?? new ChartBins(BinKind.Automatic) : throw NewerSettings.NotOfThis(Chart);
        set
        {
            _ = Bins;
            // Intervals are not formed of values that are added up by their names.
            if (value.Kind == BinKind.Categories)
                value = new ChartBins(BinKind.Categories);
            Group.Bins = value;
        }
    }

    List<double> Numbers => [.. Group.Series.Take(1).SelectMany(s => SeriesValues.Numbers(Sheet, s, SeriesPart.Values)).OfType<double>()];

    /// <summary>The width of the intervals and how many are drawn; of names each is one, 1 wide.</summary>
    (double Width, int Count) Drawn => Bins.Kind == BinKind.Categories
        ? (1, Math.Max(1, Group.Series.Take(1).SelectMany(s => SeriesValues.Of(Sheet, s, SeriesPart.Categories)).Select(v => v.ToString()).Distinct().Count())) : Binning.Of(Numbers, Bins);
}

partial class SeriesObject
{
    static void DescribeNewer(VbaTypeBuilder<SeriesObject> t)
    {
        t.Property("ParentDataLabelOption As XlParentDataLabelOptions", o => (int)(o.Newer(ChartKind.Treemap).ParentLabels ?? ParentLabels.None),
            (o, value) => o.Newer(ChartKind.Treemap).ParentLabels = Of<ParentLabels>(value, 2));
        t.Property("QuartileCalculationInclusiveMedian As Boolean", o => o.Newer(ChartKind.BoxWhisker).Box!.InclusiveMedian, (o, value) =>
            o.Newer(ChartKind.BoxWhisker).Box = o.Series.Box! with { InclusiveMedian = value.ToBoolean() });
        // Excel draws the values in this order, and writes a file it cannot open itself (measured): it is kept beside the chart here.
        t.Property("ValueSortOrder As XlValueSortOrder", o => o.Newer() is { } && o.SetAside.GetValueOrDefault("ValueSortOrder") is int kept ? kept : 0, (o, value) =>
        {
            _ = o.Newer();
            o.SetAside["ValueSortOrder"] = value.ToInt32() is >= 0 and <= 2 and var order ? order : throw ExcelErrors.Invalid();
        });

        // Maps. Nobody has asked Excel for these: it would send the names of the places to a service. They are as its description says.
        t.Property("GeoMappingLevel As XlGeoMappingLevel", o => (int)o.Map.Area, (o, value) => o.Map = o.Map with { Area = Of<MapArea>(value, 7) });
        t.Property("GeoProjectionType As XlGeoProjectionType", o => (int)o.Map.Projection, (o, value) => o.Map = o.Map with { Projection = Of<MapProjection>(value, 4) });
        t.Property("RegionLabelOption As XlRegionLabelOptions", o => (int)o.Map.Names, (o, value) => o.Map = o.Map with { Names = Of<MapNames>(value, 2) });
        t.Property("SeriesColorGradientStyle As XlSeriesColorGradientStyle", o => o.MapColored.Middle != null ? 1 : 0, (o, value) => o.MapColored = Of<GradientSort>(value, 1) switch
        {
            GradientSort.Sequential => o.MapColored with { Middle = null },
            _ => o.MapColored with { Middle = o.MapColored.Middle ?? new MapColor() },
        });
        t.Get("SeriesColorMinGradientStop As ChartSeriesGradientStopData", o => new MapStopObject(o, 0));
        t.Get("SeriesColorMidGradientStop As ChartSeriesGradientStopData", o => o.MapColored.Middle != null ? new MapStopObject(o, 1) : throw DrawingErrors.Failed());
        t.Get("SeriesColorMaxGradientStop As ChartSeriesGradientStopData", o => new MapStopObject(o, 2));

        static T Of<T>(VbaValue value, int most) where T : struct, Enum => value.ToInt32() is >= 0 and var number && number <= most ? (T)(object)number : throw ExcelErrors.Invalid();
    }

    enum GradientSort { Sequential, Diverging }

    ChartSeries Newer(params ChartKind[] kinds) => NewerSettings.Of(Chart, kinds) is { } ? Series : throw NewerSettings.NotOfThis(Chart);

    MapDetails Map
    {
        get => Newer(ChartKind.RegionMap).Map!;
        set => Newer(ChartKind.RegionMap).Map = value;
    }

    internal MapColors MapColored
    {
        get => Newer(ChartKind.RegionMap).MapColors ?? new MapColors(new MapColor(), new MapColor());
        set => Newer(ChartKind.RegionMap).MapColors = value;
    }
}

static class NewerSettings
{
    /// <summary>The chart, where it is of one of the kinds, or of any newer one where none is named; else null.</summary>
    public static Chart? Of(Chart chart, params ChartKind[] kinds) => chart.Extended && (kinds.Length == 0 || kinds.Contains(chart.Kind)) ? chart : null;

    /// <summary>What a chart says to a setting of another kind: the newer ones 440, those from before 445 (measured).</summary>
    public static VbaException NotOfThis(Chart chart) => chart.Extended ? DrawingErrors.Failed() : ExcelErrors.NotDone("a chart of this kind has no such setting");

    /// <summary>SetProperty and GetProperty, which Excel has for settings to come: it knows none of the names anybody has tried (measured).</summary>
    public static void DescribeProperties<T>(VbaTypeBuilder<T> t) where T : VbaObject
    {
        t.Method("SetProperty(ID As String, Value)", (_, _) => throw Unknown());
        t.Method("GetProperty(ID As String) As Variant", (_, _) => throw Unknown());

        static VbaException Unknown() => new(-2147220480, "The chart has no property of this name.");
    }
}

/// <summary>ChartSeriesGradientStopData: a color a map gives its values, and where among them it stands.</summary>
sealed class MapStopObject(SeriesObject series, int place) : SheetPart(series.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<MapStopObject>("ChartSeriesGradientStopData", t =>
    {
        t.Get("StopColor As SeriesGradientStopColorFormat", o => new MapStopColorObject(o));
        t.Property("StopPositionType As XlGradientStopPositionType", o => (int)o.Stop.Stop, (o, value) => o.Stop = value.ToInt32() is >= 0 and <= 2 and var kind ? o.Stop with { Stop = (MapStop)kind } : throw ExcelErrors.Invalid());
        t.Property("StopValue As String", o => o.Stop.Value.ToString(System.Globalization.CultureInfo.InvariantCulture), (o, value) => o.Stop = o.Stop with { Value = value.ToDouble() });
        t.Inherits(Shared);
    });

    public MapColor Stop
    {
        get => place switch { 0 => series.MapColored.Minimum, 1 => series.MapColored.Middle ?? new MapColor(), _ => series.MapColored.Maximum };
        set => series.MapColored = place switch { 0 => series.MapColored with { Minimum = value }, 1 => series.MapColored with { Middle = value }, _ => series.MapColored with { Maximum = value } };
    }

    public override VbaObject? Parent => series;

    public override VbaType Type => Described;
}

/// <summary>SeriesGradientStopColorFormat: that color.</summary>
sealed class MapStopColorObject(MapStopObject stop) : SheetPart(stop.Sheet)
{
    // The colors of the theme by the numbers of Office (dark 1, light 1, dark 2, light 2, the accents, the links, and text and background once more), and by those of files.
    static readonly int[] Themed = [-1, 1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11, 1, 0, 3, 2];

    public static readonly VbaType Described = VbaType.Of<MapStopColorObject>("SeriesGradientStopColorFormat", t =>
    {
        t.Property("RGB As Long", o => Colors.Of(o.Book, o.Color), (o, value) => o.Color = Colors.From(value.ToInt32()));
        t.Property("ObjectThemeColor As MsoThemeColorIndex", o => o.Color.Kind == ColorKind.Theme ? Array.IndexOf(Themed, o.Color.Index, 1) : 0, (o, value) =>
            o.Color = value.ToInt32() is >= 1 and <= 16 and var number ? StyleColor.FromTheme(Themed[number]) : throw DrawingErrors.Bad());
        t.Property("TintAndShade As Single", o => (float)o.Color.Tint, (o, value) => o.Color = value.ToDouble() is >= -1 and <= 1 and var tint ? o.Color with { Tint = tint } : throw DrawingErrors.Bad());
        t.Kept("Transparency As Single", 0);
        t.Get("Type As MsoColorType", o => o.Color.Kind == ColorKind.Theme ? 2 : 1);
        t.Inherits(Shared);
    });

    /// <summary>A map without colors of its own has shades of the first accent, the greatest value in the accent itself (decided so).</summary>
    StyleColor Color
    {
        get => stop.Stop.Color ?? StyleColor.FromTheme(4);
        set => stop.Stop = stop.Stop with { Color = value };
    }

    public override VbaObject? Parent => stop;

    public override VbaType Type => Described;
}
