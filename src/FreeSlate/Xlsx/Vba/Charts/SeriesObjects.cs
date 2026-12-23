using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>SeriesCollection: the series a chart shows, or those of a group; FullSeriesCollection: those that are filtered out as well.</summary>
sealed class SeriesSetObject(ChartObject chart, bool full, int? group = null) : SheetPart(chart.Sheet)
{
    public static readonly VbaType Shown = VbaType.Of<SeriesSetObject>("SeriesCollection", t =>
    {
        Describe(t);
        t.Method("NewSeries As Series", o => new SeriesObject(o.Holder, o.Holder.Chart.AddSeries()));
        t.Method("Add(Source, [Rowcol As XlRowCol = -4105], [SeriesLabels], [CategoryLabels], [Replace]) As Series", (o, a) => o.Add(a));
        t.Method("Extend(Source, [Rowcol], [CategoryLabels])", (o, a) => o.Extend(a));
        t.Refused("Paste", "takes cells from the clipboard");
    }), Full = VbaType.Of<SeriesSetObject>("FullSeriesCollection", Describe);

    static void Describe(VbaTypeBuilder<SeriesSetObject> t)
    {
        t.Collection<SeriesSetObject>("Series", o => o.All.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    }

    ChartObject Holder => chart;

    IReadOnlyList<ChartSeries> All => group is { } place ? chart.Chart.Groups[place].Series : full ? chart.Chart.AllSeries : chart.Chart.Series;

    VbaValue Find(VbaValue index)
    {
        var all = All;
        return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new SeriesObject(chart, all[at]) : throw ExcelErrors.CannotGet(Type.Name, "Chart");
    }

    /// <summary>What a chart gives for "SeriesCollection" and "SeriesCollection(1)".</summary>
    public static VbaValue Of(ChartObject chart, VbaArguments a, bool full, int? group = null) => new SeriesSetObject(chart, full, group) is var all && a.Has(0) ? all.Find(a[0]) : all;

    /// <summary>Series of cells: one for each row or column of them, with their names in the first cell where the macro says so or a text stands there.</summary>
    VbaValue Add(VbaArguments a)
    {
        if (ChartReferences.Literal(a[0]) is var (points, numbers))
        {
            var said = chart.Chart.AddSeries();
            said.SetValues(points, numbers);
            return new SeriesObject(chart, said);
        }
        var range = a[0].AsObject as RangeObject ?? new RangeObject(Sheet, RangeRef.Parse(a[0].ToText().TrimStart('=')));
        var area = range.Area;
        var rows = a.Whole(1, -4105) switch { 1 => true, 2 => false, _ => area.Columns > area.Rows };
        var lines = rows ? area.Rows : area.Columns;
        var from = range.Sheet;
        CellRef At(int line, int place) => rows ? new CellRef(area.Row + line, area.Column + place) : new CellRef(area.Row + place, area.Column + line);
        var labelled = a.Flag(2, !from[At(lines - 1, 0).Row, At(lines - 1, 0).Column].IsEmpty && from[At(lines - 1, 0).Row, At(lines - 1, 0).Column].Kind == ValueKind.Text);
        var categories = a.Flag(3, false) && lines > 1;
        var length = rows ? area.Columns : area.Rows;
        string Cells(int line) => from.Absolute(new RangeRef(At(line, labelled ? 1 : 0).Row, At(line, labelled ? 1 : 0).Column, At(line, length - 1).Row, At(line, length - 1).Column));
        ChartSeries? made = null;
        for (var line = categories ? 1 : 0; line < lines; line++)
            made = chart.Chart.AddSeries(Cells(line), labelled ? "=" + from.Absolute(new RangeRef(At(line, 0))) : null, categories ? Cells(0) : chart.Chart.Series is [var first, ..] ? first.Categories : null);
        return made != null ? new SeriesObject(chart, made) : throw ExcelErrors.Failed();
    }

    /// <summary>More points for the series there are: the cells that follow theirs.</summary>
    void Extend(VbaArguments a)
    {
        var range = a[0].AsObject as RangeObject ?? new RangeObject(Sheet, RangeRef.Parse(a[0].ToText().TrimStart('=')));
        var all = chart.Chart.Series;
        var area = range.Area;
        var rows = a.Has(1) ? a[1].ToInt32() == 1 : area.Rows == all.Count && area.Columns != all.Count;
        for (var i = 0; i < all.Count && i < (rows ? area.Rows : area.Columns); i++)
        {
            var more = range.Sheet.Absolute(rows ? new RangeRef(area.Row + i, area.Column, area.Row + i, area.LastColumn) : new RangeRef(area.Row, area.Column + i, area.LastRow, area.Column + i));
            all[i].Values = all[i].Values is { } before ? Joined(before, more) : more;
        }
    }

    /// <summary>Two references as one: a single area where the second goes on where the first ends.</summary>
    static string Joined(string one, string other) => "(" + one.TrimStart('(').TrimEnd(')') + "," + other + ")";

    public override VbaObject? Parent => chart;

    public override VbaType Type => full ? Full : Shown;
}

/// <summary>Series: a series of a chart.</summary>
sealed partial class SeriesObject(ChartObject chart, ChartSeries series) : ChartPiece(chart)
{
    readonly int index = series.Index;

    public static readonly VbaType Described = VbaType.Of<SeriesObject>("Series", t =>
    {
        DescribePiece(t, Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Property("Name As String", o => o.Shown, (o, value) => o.Rename(value));
        foreach (var (name, style) in new[] { ("Formula", ReferenceStyle.A1), ("FormulaR1C1", ReferenceStyle.R1C1), ("FormulaLocal", ReferenceStyle.A1), ("FormulaR1C1Local", ReferenceStyle.R1C1) })
            t.Property(name + " As String", o => o.Write(style, name.EndsWith("Local", StringComparison.Ordinal)), (o, value) => o.Read(value.ToText(), name.EndsWith("Local", StringComparison.Ordinal)));
        Shows("Values", SeriesPart.Values);
        Shows("XValues", SeriesPart.Categories);
        Shows("BubbleSizes", SeriesPart.Sizes);
        t.TakesObjects("Values, XValues, BubbleSizes");
        t.Property("PlotOrder As Long", o => o.Place + 1, (o, value) => o.Series.MoveTo(Math.Clamp(value.ToInt32() - 1, 0, Math.Max(0, o.Chart.Series.Count - 1))));
        t.Property("AxisGroup As XlAxisGroup", o => o.Series.OnSecondAxis ? 2 : 1, (o, value) => o.Series.OnSecondAxis = value.ToInt32() switch { 1 => false, 2 => true, _ => throw ExcelErrors.CannotSet("AxisGroup", "Series") });
        t.Property("ChartType As XlChartType", o => ChartChoices.NumberOf(o.Series.Kind, o.Series.Shape), (o, value) => o.Become(value));
        t.Method("ApplyCustomType(ChartType As XlChartType)", (o, a) => o.Become(a[0]));
        t.Property("Type As Long", o => ChartGroupObject.TypeOf(o.Series.Kind), (o, value) => o.Series.Kind = ChartGroupObject.OfType(value.ToInt32()) ?? throw ExcelErrors.CannotSet("Type", "Series"));
        t.Property("IsFiltered As Boolean", o => o.Series.Filtered, (o, value) => o.Series.Filtered = value.ToBoolean());
        t.Method("Points([Index]) As Object", (o, a) => PointsObject.Of(o, a));
        t.Get("PlotColorIndex As Long", o => o.Series.Index + 1);

        // How it is drawn.
        DescribeMarks(t, o => o.Series.Marker, (o, v) => o.Series.Marker = v, o => o.Series.MarkerSize, (o, v) => o.Series.MarkerSize = v, o => o.MarkerPlaces);
        t.Property("Smooth As Boolean", o => o.Series.Smooth, (o, value) => o.Series.Smooth = value.ToBoolean());
        t.Property("InvertIfNegative As Boolean", o => o.Series.InvertsNegative, (o, value) => o.Series.InvertsNegative = value.ToBoolean());
        t.Property("Explosion As Long", o => o.Series.Explosion, (o, value) => o.Series.Explosion = value.ToInt32() is >= 0 and <= 400 and var percent ? percent : throw ExcelErrors.CannotSet("Explosion", "Series"));
        t.Property("BarShape As XlBarShape", o => ChartChoices.Shapes.Of(o.Series.Shape), (o, value) => o.Series.Shape = ChartChoices.Shapes.Get(value, "BarShape", "Series"));
        t.Property("PictureType As XlChartPictureType", o => ChartChoices.Pictures.Of(o.Series.Look.PictureOptions.Layout), (o, value) =>
            o.Series.Look.LayPicture(ChartChoices.Pictures.Get(value, "PictureType", "Series"), o.Series.Look.PictureOptions.Unit));
        t.Property("PictureUnit2 As Double", o => o.Series.Look.PictureOptions.Unit, (o, value) =>
            o.Series.Look.LayPicture(PictureLayout.StackByUnit, value.ToDouble() is > 0 and var unit ? unit : throw ExcelErrors.CannotSet("PictureUnit2", "Series")));
        t.Property("PictureUnit As Long", o => (int)o.Series.Look.PictureOptions.Unit, (o, value) => o.Let("PictureUnit2", value));
        t.Property("Has3DEffect As Boolean", o => o.Series.Kind == ChartKind.Bubble3D, (o, value) => o.Series.Kind = value.ToBoolean() ? ChartKind.Bubble3D : ChartKind.Bubble);
        t.Kept("ApplyPictToSides As Boolean", true);
        t.Kept("ApplyPictToFront As Boolean", true);
        t.Kept("ApplyPictToEnd As Boolean", true);
        t.Refused("InvertColor, InvertColorIndex", "the color of negative values is said through the fill's extension, which is kept");
        t.Refused("ParentDataLabelOption, QuartileCalculationInclusiveMedian, ValueSortOrder, GeoProjectionType, GeoMappingLevel, RegionLabelOption, SeriesColorGradientStyle, SeriesColorMinGradientStop, SeriesColorMidGradientStop, SeriesColorMaxGradientStop",
            "settings of the newer kinds are kept but not changed here");

        // Labels, trend lines, error bars.
        DescribeLabels(t, o => o.Series.Labels, (o, labels) => o.Series.Labels = labels);
        t.Property("HasDataLabels As Boolean", o => o.Series.Labels != null, (o, value) => o.Series.Labels = value.ToBoolean() ? o.Series.Labels ?? new DataLabels() : null);
        t.Method("DataLabels([Index]) As Object", (o, a) => DataLabelsObject.Of(o, a));
        t.Property("HasLeaderLines As Boolean", o => o.Series.LeaderLines, (o, value) => o.Series.LeaderLines = value.ToBoolean());
        t.Get("LeaderLines As LeaderLines", o => o.Series.LeaderLines ? new ChartLineObject(o, "LeaderLines", _ => o.Series.LeaderLineLook, _ => o.Series.LeaderLines = false) : throw ExcelErrors.CannotGet("LeaderLines", "Series"));
        t.Method("Trendlines([Index]) As Object", (o, a) => TrendlinesObject.Of(o, a));
        t.Method("ErrorBar(Direction As XlErrorBarDirection, Include As XlErrorBarInclude, Type As XlErrorBarType, [Amount], [MinusValues])", (o, a) => ErrorBarsObject.Make(o, a));
        t.Property("HasErrorBars As Boolean", o => o.Series.ErrorBars != null || o.Series.HorizontalErrorBars != null, (o, value) =>
        {
            if (value.ToBoolean())
            {
                o.Series.ErrorBars ??= new ErrorBars(ErrorAmount.StandardError, 0);
                return;
            }
            o.Series.ErrorBars = null;
            if (o.Series.HorizontalErrorBars != null)
                o.Series.HorizontalErrorBars = null;
        });
        t.Get("ErrorBars As ErrorBars", o => o.Series.ErrorBars != null || o.Series.HorizontalErrorBars != null ? new ErrorBarsObject(o) : throw ExcelErrors.CannotGet("ErrorBars", "Series"));
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, o.Holder.Drawings, false));
        t.Refused("Paste", "takes a picture or formats from the clipboard");
        t.Inherits(Shared);

        void Shows(string name, SeriesPart part) => t.Property(name, o => part == SeriesPart.Sizes ? o.Series.Sizes is { } sizes ? "=" + sizes : "" : ChartReferences.Array(SeriesValues.Of(o.Sheet, o.Series, part)), (o, value) => o.Show(part, value));
    });

    /// <summary>The series of the engine, which finds itself again by its number where another kind of chart made other markup of it.</summary>
    public ChartSeries Series => series;

    public override object Identity => (Holder.Identity, index, nameof(SeriesObject));

    /// <summary>Its place among those that are shown, from 0.</summary>
    int Place => Chart.Series.TakeWhile(s => s.Index != index).Count();

    /// <summary>Its name, or the one Excel gives a series without: "Series1".</summary>
    string Shown => Series.Name is { Length: > 0 } name ? name : (Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Datenreihen" : "Series") + (index + 1).ToString(CultureInfo.InvariantCulture);

    protected override string Named => Shown;

    /// <summary>Whether it is drawn as a line, whose fill and line are those of its markers, too (measured for the line).</summary>
    internal static bool IsLine(ChartKind kind) => kind is >= ChartKind.Line and <= ChartKind.LineMarkersPercent or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers or ChartKind.Radar or ChartKind.RadarMarkers
        or ChartKind.StockHighLowClose or ChartKind.StockOpenHighLowClose;

    protected override IReadOnlyList<ShapeLook> Fills => IsLine(Series.Kind) && Series.Marker != MarkerSymbol.None ? [Series.MarkerLook] : [Series.Look];

    protected override IReadOnlyList<ShapeLook> Lines => IsLine(Series.Kind) && Series.Marker != MarkerSymbol.None ? [Series.Look, Series.MarkerLook] : [Series.Look];

    protected override XElement? UsualFill => Themed("accent" + (index % 6 + 1).ToString(CultureInfo.InvariantCulture));

    protected override XElement? UsualLine => IsLine(Series.Kind) && Series.Kind is not (ChartKind.Scatter) ? ThemedLine("accent" + (index % 6 + 1).ToString(CultureInfo.InvariantCulture)) : null;

    LookPlaces MarkerPlaces => new(Book, _ => [Series.MarkerLook.PlaceIn(Book, () => UsualFill, () => ThemedLine("accent" + (index % 6 + 1).ToString(CultureInfo.InvariantCulture)))]);

    protected override void Remove() => Series.Delete();

    void Become(VbaValue number)
    {
        var (kind, shape) = ChartChoices.KindOf(number) ?? throw ExcelErrors.CannotSet("ChartType", "Series");
        Series.Kind = kind;
        if (shape is { } body)
            Series.Shape = body;
    }

    /// <summary>A name: a text, or a cell by "=Data!$B$1". A range gives its text.</summary>
    void Rename(VbaValue value)
    {
        Series.Name = value.ToText() is var text && text.Length > 1 && text[0] == '=' ? text[1] == '"' ? ChartReferences.Unquoted(text[1..]) : "=" + ChartReferences.Read(Sheet, text) : text;
    }

    /// <summary>Has the series show a range, the cells a text names, or the numbers and texts of an array.</summary>
    void Show(SeriesPart part, VbaValue value)
    {
        var series = Series;
        if (value.AsObject is RangeObject range)
            Refer(ChartReferences.Of(range));
        else if (ChartReferences.Literal(value) is var (points, numbers))
            series.SetValues(points, numbers || part != SeriesPart.Categories, part);
        else if (value.IsText)
        {
            if (value.ToText().Trim() is { Length: > 0 } text)
                Refer(ChartReferences.Read(Sheet, text));
            else if (part == SeriesPart.Categories)
                series.Categories = null;
            else
                throw ExcelErrors.CannotSet(part == SeriesPart.Values ? "Values" : "BubbleSizes", "Series");
        }
        else
            series.SetValues([value.ToDouble().ToString("R", CultureInfo.InvariantCulture)], true, part);

        void Refer(string cells)
        {
            switch (part)
            {
                case SeriesPart.Values: series.Values = cells; break;
                case SeriesPart.Categories: series.Categories = cells; break;
                default: series.Sizes = cells; break;
            }
        }
    }

    /// <summary>The series as a formula: =SERIES(name, categories, values, place, sizes).</summary>
    string Write(ReferenceStyle style, bool local)
    {
        var series = Series;
        var between = local ? Book.Culture.ListSeparator : ',';
        string Part(SeriesPart part, string? formula)
        {
            if (series.Literal(part) is var (numbers, points))
                return "{" + string.Join(local ? Book.Culture.ArrayColumnSeparator : ',', points.Select(p => p == null ? "#N/A" : numbers ? p : $"\"{p.Replace("\"", "\"\"", StringComparison.Ordinal)}\"")) + "}";
            return formula == null ? "" : ChartReferences.Told(Sheet, formula, style)[1..];
        }
        var name = series.NameFormula is { } cell ? ChartReferences.Told(Sheet, cell, style)[1..] : series.Name.Length > 0 ? $"\"{series.Name.Replace("\"", "\"\"", StringComparison.Ordinal)}\"" : "";
        var parts = new List<string> { name, Part(SeriesPart.Categories, series.Categories), Part(SeriesPart.Values, series.Values), (Place + 1).ToString(CultureInfo.InvariantCulture) };
        if (series.Kind is ChartKind.Bubble or ChartKind.Bubble3D)
            parts.Add(Part(SeriesPart.Sizes, series.Sizes));
        return $"={(local ? SeriesWord(Book.Culture) : "SERIES")}({string.Join(between, parts)})";
    }

    static string SeriesWord(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "DATENREIHE" : "SERIES";

    void Read(string text, bool local)
    {
        var given = text.Trim().TrimStart('=').Trim();
        var open = given.IndexOf('(', StringComparison.Ordinal);
        if (open < 0 || !given.EndsWith(')') || given[..open].Trim().ToUpperInvariant() is not ("SERIES" or "DATENREIHE"))
            throw ExcelErrors.CannotSet("Formula", "Series");
        var parts = ChartReferences.Split(given[(open + 1)..^1], local ? Book.Culture.ListSeparator : ',').ConvertAll(p => p.Trim());
        if (parts.Count is < 3 or > 5)
            throw ExcelErrors.CannotSet("Formula", "Series");
        Show(SeriesPart.Values, parts[2]);
        Show(SeriesPart.Categories, parts[1]);
        if (parts[0].Length > 0)
            Rename(parts[0][0] == '"' ? ChartReferences.Unquoted(parts[0]) : "=" + parts[0]);
        else
            Series.Name = "";
        if (parts.Count > 4 && parts[4].Length > 0)
            Show(SeriesPart.Sizes, parts[4]);
        if (parts.Count > 3 && int.TryParse(parts[3], NumberStyles.Integer, CultureInfo.InvariantCulture, out var place) && place - 1 != Place)
            Series.MoveTo(Math.Clamp(place - 1, 0, Math.Max(0, Chart.Series.Count - 1)));
    }

    /// <summary>Describes the signs at the points of lines, which a series and a point have alike.</summary>
    internal static void DescribeMarks<T>(VbaTypeBuilder<T> t, Func<T, MarkerSymbol> read, Action<T, MarkerSymbol> write, Func<T, int> size, Action<T, int> resize, Func<T, LookPlaces> places) where T : ChartPiece
    {
        t.Property("MarkerStyle As XlMarkerStyle", o => ChartChoices.Markers.Of(read(o)), (o, value) => write(o, ChartChoices.Markers.Get(value, "MarkerStyle", o.Type.Name)));
        t.Property("MarkerSize As Long", o => size(o), (o, value) => resize(o, value.ToInt32() is >= 2 and <= 72 and var points ? points : throw ExcelErrors.CannotSet("MarkerSize", o.Type.Name)));
        foreach (var (name, member, lined) in new[] { ("MarkerBackgroundColor As Long", "Color", false), ("MarkerBackgroundColorIndex As XlColorIndex", "ColorIndex", false), ("MarkerForegroundColor As Long", "Color", true),
            ("MarkerForegroundColorIndex As XlColorIndex", "ColorIndex", true) })
        {
            VbaObject Look(T o) => lined ? new DrawnBorderObject(o, places(o), true) : new DrawnInteriorObject(o, places(o));
            t.Property(name, o => Look(o).Call(member), (o, value) => Look(o).Let(member, value));
        }
    }

    public override VbaType Type => Described;
}

/// <summary>Points: the points of a series.</summary>
sealed class PointsObject(SeriesObject series) : SheetPart(series.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PointsObject>("Points", t =>
    {
        t.Collection<PointsObject>("Point", o => o.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    int Count => SeriesValues.Of(Sheet, series.Series, SeriesPart.Values).Count;

    VbaValue Find(VbaValue index) => index.ToInt32() is >= 1 and var place && place <= Math.Max(Count, 1) ? new PointObject(series, place - 1) : throw ExcelErrors.CannotGet("Points", "Series");

    public static VbaValue Of(SeriesObject series, VbaArguments a) => new PointsObject(series) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => series;

    public override VbaType Type => Described;
}

/// <summary>Point: a point of a series, a column, a slice of a pie.</summary>
sealed class PointObject(SeriesObject series, int index) : ChartPiece(series.Holder)
{
    public static readonly VbaType Described = VbaType.Of<PointObject>("Point", t =>
    {
        DescribePiece(t, Has.Name | Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete | Has.Properties);
        SeriesObject.DescribeMarks(t, o => o.Point.Marker, (o, v) => o.Point.Marker = v, o => o.Point.MarkerSize, (o, v) => o.Point.MarkerSize = v, o => new LookPlaces(o.Book, _ => [o.Point.MarkerLook.PlaceIn(o.Book)]));
        t.Property("Explosion As Long", o => o.Point.Explosion, (o, value) => o.Point.Explosion = value.ToInt32() is >= 0 and <= 400 and var percent ? percent : throw ExcelErrors.CannotSet("Explosion", "Point"));
        t.Property("InvertIfNegative As Boolean", o => o.Series.Series.InvertsNegative, (o, value) => o.Series.Series.InvertsNegative = value.ToBoolean());
        t.Property("SecondaryPlot As Boolean", o => o.Point.InSecondPlot, (o, value) => o.Point.InSecondPlot = value.ToBoolean());
        SeriesObject.DescribeLabels(t, o => o.Point.Label, (o, labels) => o.Point.Label = labels);
        t.Property("HasDataLabel As Boolean", o => o.Point.Label != null, (o, value) => o.Point.Label = value.ToBoolean() ? o.Point.Label ?? o.Series.Series.Labels ?? new DataLabels() : null);
        t.Get("DataLabel As DataLabel", o => o.Point.Label != null ? new PointLabelObject(o.Series, o.Index) : throw ExcelErrors.CannotGet("DataLabel", "Point"));
        t.Property("PictureType As XlChartPictureType", o => o.Series.Call("PictureType"), (o, value) => o.Series.Let("PictureType", value));
        t.Property("PictureUnit As Long", o => o.Series.Call("PictureUnit"), (o, value) => o.Series.Let("PictureUnit", value));
        t.Property("PictureUnit2 As Double", o => o.Series.Call("PictureUnit2"), (o, value) => o.Series.Let("PictureUnit2", value));
        t.Property("Has3DEffect As Boolean", o => o.Series.Call("Has3DEffect"), (o, value) => o.Series.Let("Has3DEffect", value));
        t.Kept("ApplyPictToSides As Boolean", true);
        t.Kept("ApplyPictToFront As Boolean", true);
        t.Kept("ApplyPictToEnd As Boolean", true);
        t.Refused("IsTotal", "settings of the newer kinds are kept but not changed here");
        t.Refused("Left, Top, Width, Height, PieSliceLocation", "is where the chart draws a point, which is not told here");
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, o.Holder.Drawings, false));
        t.Refused("Paste", "takes a picture from the clipboard");
        t.Inherits(Shared);
    });

    SeriesObject Series => series;

    int Index => index;

    ChartPoint Point => series.Series.Point(index);

    public override object Identity => (series.Identity, index);

    public override VbaObject? Parent => series;

    protected override string Named => $"S{series.Call("PlotOrder").ToInt32().ToString(CultureInfo.InvariantCulture)}P{(index + 1).ToString(CultureInfo.InvariantCulture)}";

    protected override IReadOnlyList<ShapeLook> Fills => SeriesObject.IsLine(series.Series.Kind) && Point.Marker != MarkerSymbol.None ? [Point.MarkerLook] : [Point.Look];

    protected override IReadOnlyList<ShapeLook> Lines => SeriesObject.IsLine(series.Series.Kind) && Point.Marker != MarkerSymbol.None ? [Point.Look, Point.MarkerLook] : [Point.Look];

    /// <summary>A point nothing is said of looks as its series, and in a pie each has a color of its own.</summary>
    protected override XElement? UsualFill => new FillFormat(series.Series.Look.PlaceIn(Book)).Said is { } own ? own
        : Themed("accent" + ((series.Series.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded ? index : series.Series.Index) % 6 + 1).ToString(CultureInfo.InvariantCulture));

    protected override XElement? UsualLine => new LineFormat(series.Series.Look.PlaceIn(Book)).Said;

    protected override void Remove() => throw ExcelErrors.MethodFailed("Delete", "Point");

    public override VbaType Type => Described;
}
