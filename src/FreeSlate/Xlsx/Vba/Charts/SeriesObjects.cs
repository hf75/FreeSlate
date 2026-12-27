using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>SeriesCollection: the series a chart shows, or those of a group; FullSeriesCollection: those that are filtered out as well.</summary>
sealed partial class SeriesSetObject(ChartObject chart, bool full, int? group = null) : SheetPart(chart.Sheet)
{
    public static readonly VbaType Shown = VbaType.Of<SeriesSetObject>("SeriesCollection", t =>
    {
        Describe(t);
        t.Method("NewSeries As Series", o => new SeriesObject(o.Holder, o.Holder.Chart.AddSeries()));
        t.Method("Add(Source, [Rowcol As XlRowCol = -4105], [SeriesLabels], [CategoryLabels], [Replace]) As Series", (o, a) => o.Add(a));
        t.Method("Extend(Source, [Rowcol], [CategoryLabels])", (o, a) => o.Extend(a));
        t.Method("Paste([Rowcol As XlRowCol = -4105], [SeriesLabels], [CategoryLabels], [Replace], [NewSeries]) As Variant", (o, a) => o.Paste(a));
        t.After("Add", o => o.Holder.CalculatedAsync(2));
        t.After("Extend", o => o.Holder.CalculatedAsync());
    }), Full = VbaType.Of<SeriesSetObject>("FullSeriesCollection", Describe);

    static void Describe(VbaTypeBuilder<SeriesSetObject> t)
    {
        t.Collection<SeriesSetObject>("Series", o => o.All.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    }

    ChartObject Holder => chart;

    IReadOnlyList<ChartSeries> All => [.. (group is { } place ? chart.Chart.Groups[place].Series : full ? chart.Chart.AllSeries : chart.Chart.Series).Where(s => !SeriesValues.AreHidden(chart.Sheet, s))];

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
        if (chart.Chart.OfTable)
            throw DrawingErrors.Failed();
        if (ChartReferences.Literal(a[0]) is var (points, numbers))
        {
            var said = chart.Chart.AddSeries();
            said.SetValues(points, numbers);
            return new SeriesObject(chart, said);
        }
        var range = a[0].AsObject as RangeObject ?? new RangeObject(Sheet, RangeRef.Parse(a[0].ToText().TrimStart('=')));
        var areas = range.Areas;
        var rows = a.Whole(1, -4105) switch { 1 => true, 2 => false, _ => areas.Sum(r => r.Columns) > areas[0].Rows };
        // Several blocks are one where they have the same rows, or the same columns.
        var all = areas.SelectMany(r => Enumerable.Range(0, rows ? r.Rows : r.Columns).Select(i => rows ? new RangeRef(r.Row + i, r.Column, r.Row + i, r.LastColumn) : new RangeRef(r.Row, r.Column + i, r.LastRow, r.Column + i))).ToList();
        if (all.Exists(l => rows ? l.Column != all[0].Column || l.LastColumn != all[0].LastColumn : l.Row != all[0].Row || l.LastRow != all[0].LastRow))
            throw ExcelErrors.Failed();
        var (lines, from) = (all.Count, range.Sheet);
        CellRef At(int line, int place) => rows ? new CellRef(all[line].Row, all[line].Column + place) : new CellRef(all[line].Row + place, all[line].Column);
        var labelled = a.Flag(2, !from[At(lines - 1, 0).Row, At(lines - 1, 0).Column].IsEmpty && from[At(lines - 1, 0).Row, At(lines - 1, 0).Column].Kind == ValueKind.Text);
        var categories = a.Flag(3, false) && lines > 1;
        var length = rows ? all[0].Columns : all[0].Rows;
        string Cells(int line) => from.Absolute(new RangeRef(At(line, labelled ? 1 : 0).Row, At(line, labelled ? 1 : 0).Column, At(line, length - 1).Row, At(line, length - 1).Column));
        ChartSeries? made = null;
        for (var line = categories ? 1 : 0; line < lines; line++)
            made = chart.Chart.AddSeries(Cells(line), labelled ? "=" + from.Absolute(new RangeRef(At(line, 0))) : null, categories ? Cells(0) : chart.Chart.Series is [var first, ..] ? first.Categories : null);
        return made != null ? new SeriesObject(chart, made) : throw ExcelErrors.Failed();
    }

    /// <summary>More points for the series there are: the cells that follow theirs.</summary>
    void Extend(VbaArguments a)
    {
        if (chart.Chart.OfTable)
            throw DrawingErrors.Failed();
        var range = a[0].AsObject as RangeObject ?? new RangeObject(Sheet, RangeRef.Parse(a[0].ToText().TrimStart('=')));
        var all = chart.Chart.Series;
        var area = range.Area;
        // Cells that go on where those of the series end are theirs, column by column or row by row, whatever stands beside them (measured).
        var longer = all.Select(s => s.Values is { } cells ? Followed(cells, range.Sheet, area) : null).ToList();
        if (longer.Exists(l => l != null))
        {
            for (var i = 0; i < all.Count; i++)
            {
                if (longer[i] is { } more)
                    all[i].Values = more;
            }
            return;
        }
        var rows = a.Has(1) ? a[1].ToInt32() == 1 : area.Rows == all.Count && area.Columns != all.Count;
        for (var i = 0; i < all.Count && i < (rows ? area.Rows : area.Columns); i++)
        {
            var more = range.Sheet.Absolute(rows ? new RangeRef(area.Row + i, area.Column, area.Row + i, area.LastColumn) : new RangeRef(area.Row, area.Column + i, area.LastRow, area.Column + i));
            all[i].Values = all[i].Values is { } before ? Joined(before, more) : more;
        }
    }

    /// <summary>The cells of a series with those of an area that lie right behind them in the same line; null where there are none.</summary>
    static string? Followed(string cells, Worksheet sheet, RangeRef area)
    {
        var bang = cells.LastIndexOf('!');
        if (bang < 0 || !RangeRef.TryParse(cells.AsSpan(bang + 1), out var own) || ChartValues.SheetOf(cells).Item1 != sheet.Name)
            return null;
        if (own.Columns == 1 && area.Row == own.LastRow + 1 && area.Column <= own.Column && area.LastColumn >= own.Column)
            return sheet.Absolute(new RangeRef(own.Row, own.Column, area.LastRow, own.Column));
        if (own.Rows == 1 && area.Column == own.LastColumn + 1 && area.Row <= own.Row && area.LastRow >= own.Row)
            return sheet.Absolute(new RangeRef(own.Row, own.Column, own.Row, area.LastColumn));
        return null;
    }

    /// <summary>Two references as one: a single area where the second goes on where the first ends.</summary>
    static string Joined(string one, string other) => "(" + one.TrimStart('(').TrimEnd(')') + "," + other + ")";

    public override VbaObject? Parent => chart;

    public override VbaType Type => full ? Full : Shown;
}

/// <summary>Series: a series of a chart.</summary>
sealed partial class SeriesObject(ChartObject chart, ChartSeries series) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => (3, Series.Index + 1, -1);

    readonly int index = series.Index;

    public static readonly VbaType Described = VbaType.Of<SeriesObject>("Series", t =>
    {
        DescribePiece(t, Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Property("Name As String", o => o.Shown, (o, value) => o.Rename(value));
        foreach (var (name, style) in new[] { ("Formula", ReferenceStyle.A1), ("FormulaR1C1", ReferenceStyle.R1C1), ("FormulaLocal", ReferenceStyle.A1), ("FormulaR1C1Local", ReferenceStyle.R1C1) })
            t.Property(name + " As String", o => o.Write(style, name.EndsWith("Local", StringComparison.Ordinal)), (o, value) => o.Read(value.ToText(), name.EndsWith("Local", StringComparison.Ordinal)));
        Shows("Values", SeriesPart.Values);
        Shows("XValues", SeriesPart.Categories);
        t.Property("BubbleSizes", o => o.Sizes, (o, value) => o.Show(SeriesPart.Sizes, value));
        t.TakesObjects("Values, XValues, BubbleSizes");
        t.Property("PlotOrder As Long", o => o.Series.Filtered ? 0 : o.Place + 1, (o, value) => o.MoveTo(value.ToInt32() - 1));
        t.Property("AxisGroup As XlAxisGroup", o => o.Series.OnSecondAxis ? 2 : 1, (o, value) => Combined(() => o.Series.OnSecondAxis = o.Holder.IsDeep ? throw ExcelErrors.CannotSet("AxisGroup", "Series") : value.ToInt32() switch { 1 => false, 2 => true, _ => o.Series.OnSecondAxis }));
        t.After("Name, Values, XValues, PlotOrder", o => o.Holder.CalculatedAsync());
        t.After("Formula, FormulaR1C1, FormulaLocal, FormulaR1C1Local", async o =>
        {
            // Excel goes by the chart that is active, for which it makes this one for the while (measured).
            await o.Excel.RaiseAsync(o.Holder, "Activate");
            await o.Holder.CalculatedAsync(3);
            await o.Excel.RaiseAsync(o.Holder, "Select", o.Picked!.Value.Element, o.Picked.Value.First, -1);
        });
        t.After("AxisGroup", async o => await o.Excel.RaiseAsync(o.Holder, "Select", o.Picked!.Value.Element, o.Picked.Value.First, -1));
        t.Property("ChartType As XlChartType", o => o.Number, (o, value) => o.Become(value));
        t.Method("ApplyCustomType(ChartType As XlChartType)", (o, a) => o.Become(a[0]));
        t.Property("Type As Long", o => ChartGroupObject.ToldTypeOf(o.Series.Kind), (o, value) => o.Series.Kind = ChartGroupObject.OfType(value.ToInt32()) ?? throw ExcelErrors.CannotSet("Type", "Series"));
        t.Property("IsFiltered As Boolean", o => o.Series.Filtered, (o, value) => o.Series.Filtered = value.ToBoolean());
        t.Method("Points([Index]) As Object", (o, a) => PointsObject.Of(o, a));
        t.Get("PlotColorIndex As Long", o => o.Series.Index + 1);

        // How it is drawn.
        DescribeMarks(t, o => o.HasSigns ? o.Series.Marker : o.SetAside.GetValueOrDefault("Marker") as MarkerSymbol? ?? MarkerSymbol.None, (o, v) =>
        {
            // A filled net keeps it for the day it becomes one of lines.
            if (o.Series.Kind == ChartKind.RadarFilled)
                o.SetAside["Marker"] = v;
            else
                o.Series.Marker = v;
        }, o => o.HasSigns && o.Series.Marker == MarkerSymbol.Automatic ? AutomaticSize : o.Series.MarkerSize, (o, v) => o.Series.MarkerSize = v,
            o => o.HasSigns || o.Series.Kind == ChartKind.RadarFilled ? o.MarkerPlaces : throw ExcelErrors.Failed(), o => o.Series.MarkerSaid);
        t.Property("Smooth As Boolean", o => IsLine(o.Series.Kind) && o.Series.Kind is not (ChartKind.Radar or ChartKind.RadarMarkers) || o.Series.Kind is >= ChartKind.Bubble and <= ChartKind.Bubble3D or >= ChartKind.Area and <= ChartKind.AreaPercent
            ? o.Series.Smooth : throw ExcelErrors.CannotGet("Smooth", "Series"), (o, value) => o.Series.Smooth = value.ToBoolean());
        t.Property("InvertIfNegative As Boolean", o => o.Series.InvertsNegative, (o, value) => o.Series.InvertsNegative = value.ToBoolean());
        t.Property("Explosion As Long", o => o.Series.Explosion, (o, value) => o.Series.Explosion = value.ToInt32() is >= 0 and <= 400 and var percent && o.IsOutermost ? percent : throw ExcelErrors.CannotSet("Explosion", "Series"));
        t.Property("BarShape As XlBarShape", o => ChartChoices.Shapes.Of(o.Body), (o, value) => o.Body = AxisObject.Known(ChartChoices.Shapes, value));
        DescribePictures(t, o => o.Series.Look);
        t.Property("Has3DEffect As Boolean", o => o.Series.Kind == ChartKind.Bubble3D, (o, value) => o.Series.Kind = value.ToBoolean() ? ChartKind.Bubble3D : ChartKind.Bubble);
        foreach (var side in new[] { "Sides", "Front", "End" })
            t.Property($"ApplyPictTo{side} As Boolean", _ => throw ExcelErrors.NotForIt(), (_, _) => throw ExcelErrors.NotForIt());
        t.Property("InvertColor As Long", o => o.Inverse, (o, value) => o.Inverse = DrawnColors.Of(value));
        t.Property("InvertColorIndex As Long", o => Colors.Nearest(o.Book, o.Inverse), (o, value) => o.Inverse = DrawnColors.OfIndex(o.Book, value, "Series"));
        DescribeNewer(t);

        // Labels, trend lines, error bars.
        DescribeLabels(t, o => o.Series.Kind, o => o.Series.Labels, (o, labels) => o.Series.Labels = labels);
        t.Property("HasDataLabels As Boolean", o => ChartGroupObject.TypeOf(o.Series.Kind) == -4103 ? throw ExcelErrors.NotForIt() : o.Series.Labels != null, (o, value) => o.Series.Labels = value.ToBoolean() ? o.Series.Labels ?? new DataLabels() : null);
        t.Method("DataLabels([Index]) As Object", (o, a) => DataLabelsObject.Of(o, a));
        // Told as they were set, and as there as long as nobody set them, labels or none (measured).
        t.Property("HasLeaderLines As Boolean", o => o.LeadsToLabels, (o, value) =>
        {
            o.SetAside.Remove("HasLeaderLines");
            if (!value.ToBoolean())
                o.SetAside["HasLeaderLines"] = false;
            if (o.Series.Labels != null)
                o.Series.LeaderLines = value.ToBoolean();
        });
        t.Get("LeaderLines As LeaderLines", o => !o.LeadsToLabels ? throw DrawingErrors.Bad()
            : new ChartLineObject(o, "LeaderLines", chart => o.Series.LeaderLines ? o.Series.LeaderLineLook : ChartLineObject.Aside(chart, o.Series.Element, "leaderLines"), _ => o.Series.LeaderLines, _ => o.Let("HasLeaderLines", false)));
        t.Method("Trendlines([Index]) As Object", (o, a) => TrendlinesObject.Of(o, a));
        t.Method("ErrorBar(Direction As XlErrorBarDirection, Include As XlErrorBarInclude, Type As XlErrorBarType, [Amount], [MinusValues])", (o, a) => ErrorBarsObject.Make(o, a));
        t.Property("HasErrorBars As Boolean", o => o.Upright != null || o.Across != null, (o, value) =>
        {
            // Points and bubbles get them both ways.
            o.Upright = value.ToBoolean() ? o.Upright ?? new ErrorBars(ErrorAmount.StandardError, 0) : null;
            o.Across = value.ToBoolean() ? o.Across ?? new ErrorBars(ErrorAmount.StandardError, 0) : null;
        });
        t.Get("ErrorBars As ErrorBars", o => o.Upright != null || o.Across != null ? new ErrorBarsObject(o) : throw DrawingErrors.Failed());
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, o.Holder.Drawings, false));
        t.Method("Paste As Variant", o =>
        {
            o.PastePicture();
            return (VbaValue)true;
        });
        t.Inherits(Shared);

        void Shows(string name, SeriesPart part) => t.Property(name, o => ChartReferences.Array(o.Told(part)), (o, value) => o.Show(part, value));
    });

    /// <summary>The series of the engine, which finds itself again by its number where another kind of chart made other markup of it.</summary>
    public ChartSeries Series
    {
        get
        {
            Excel.Settle(Book);
            return series;
        }
    }

    public override object Identity => (Holder.Identity, index, nameof(SeriesObject));

    /// <summary>The series drawn alike on the same axes; one that is filtered out is counted among all.</summary>
    IReadOnlyList<ChartSeries> Beside => Chart.Groups.Select(g => g.Series).FirstOrDefault(all => all.Any(s => s.Index == index)) ?? Chart.AllSeries;

    /// <summary>Its place among those drawn alike on the same axes, from 0 (measured: a line among columns is the first of its own, those filtered out are not counted).</summary>
    int Place => Beside.TakeWhile(s => s.Index != index).Count(s => !s.Filtered);

    /// <summary>Its place among all, from 0: the last its formula says (measured).</summary>
    int Rank => Chart.AllSeries.TakeWhile(s => s.Index != index).Count();

    void MoveTo(int place)
    {
        var beside = Beside;
        if (place < 0 || place >= beside.Count)
            throw ExcelErrors.CannotSet("PlotOrder", "Series");
        if (beside[place].Index != index)
            Series.MoveTo(Chart.Series.TakeWhile(s => s.Index != beside[place].Index).Count());
    }

    public override VbaObject? Parent => Chart.Groups.ToList().FindIndex(g => g.Series.Any(s => s.Index == index)) is >= 0 and var group ? new ChartGroupObject(Holder, group) : Holder;

    /// <summary>What was set of series that their sort of chart has no place for in the file.</summary>
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<XElement, Dictionary<string, object?>> Remembered = [];

    public Dictionary<string, object?> SetAside => Remembered.GetOrCreateValue(Series.Element);

    bool LeadsToLabels => Series.LeaderLines || !SetAside.ContainsKey("HasLeaderLines");

    /// <summary>Whether its sort of chart keeps error bars in the file: pies, nets and charts in depth do not, but tell macros what they set all the same (measured).</summary>
    bool HasBars => ChartGroupObject.TypeOf(Series.Kind) is 1 or 2 or 3 or 4 or -4169 && Series.Kind is not (ChartKind.StockVolumeHighLowClose or ChartKind.StockVolumeOpenHighLowClose);

    /// <summary>The error bars up and down.</summary>
    public ErrorBars? Upright
    {
        get => HasBars ? Series.ErrorBars : SetAside.GetValueOrDefault("ErrorBars") as ErrorBars;
        set
        {
            if (!HasBars)
                SetAside["ErrorBars"] = value;
            else if (value != Series.ErrorBars)
                Series.ErrorBars = value;
        }
    }

    /// <summary>Those to the left and right, which only points and bubbles have; for others setting them does nothing (measured).</summary>
    public ErrorBars? Across
    {
        get => ChartGroupObject.TypeOf(Series.Kind) == -4169 ? Series.HorizontalErrorBars : null;
        set
        {
            if (ChartGroupObject.TypeOf(Series.Kind) == -4169 && value != Series.HorizontalErrorBars)
                Series.HorizontalErrorBars = value;
        }
    }

    /// <summary>What columns in three dimensions are shaped like; other charts in depth keep what is said (measured).</summary>
    public ColumnShape Body
    {
        get => HasBodies ? Series.Shape : SetAside.GetValueOrDefault("BarShape") as ColumnShape? ?? ColumnShape.Box;
        set
        {
            if (HasBodies)
                Series.Shape = value;
            else
                SetAside["BarShape"] = value;
        }
    }

    bool HasBodies => ChartGroupObject.TypeOf(Series.Kind) is -4099 or -4100;

    /// <summary>
    /// Describes how the picture that fills a series, a point or a legend's key lies in it. A fill that is no picture refuses to be told, and there is a unit
    /// only where pictures are stacked by it, at first 1 (measured: vbaexcel3/36, Pictures).
    /// </summary>
    internal static void DescribePictures<T>(VbaTypeBuilder<T> t, Func<T, ShapeLook> look) where T : VbaObject
    {
        t.Property("PictureType As XlChartPictureType", o => ChartChoices.Pictures.Of(look(o).PictureOptions.Layout), (o, value) =>
        {
            var layout = ChartChoices.Pictures.Get(value, "PictureType", o.Type.Name);
            Lay(o, layout, look(o).PictureOptions is (PictureLayout.StackByUnit, var had) && layout == PictureLayout.StackByUnit ? had : 1);
        });
        t.Property("PictureUnit As Long", o => Unit(o), LetUnit);
        t.Property("PictureUnit2 As Double", o => Unit(o), LetUnit);

        double Unit(T o) => look(o) is { Picture: not null, PictureOptions: (PictureLayout.StackByUnit, var unit) } ? unit : 0;

        void LetUnit(T o, VbaValue value) => Lay(o, PictureLayout.StackByUnit, value.ToDouble() is var unit && (unit > 0 || look(o).Picture == null) ? unit : throw ExcelErrors.CannotSet("PictureUnit2", o.Type.Name));

        void Lay(T o, PictureLayout layout, double unit)
        {
            if (look(o) is not { Picture: not null } pictured)
                throw DrawingErrors.Failed();
            pictured.LayPicture(layout, unit);
        }
    }

    /// <summary>The sizes of its bubbles, as Excel tells them: ones where nobody gave any (measured).</summary>
    VbaValue Sizes => Series.Kind is not (ChartKind.Bubble or ChartKind.Bubble3D) ? throw ExcelErrors.Invalid() : Series.Sizes is { } cells ? cells : "{" + string.Join(",", SizesSaid) + "}";

    IEnumerable<string> SizesSaid => Series.Literal(SeriesPart.Sizes) is var (_, points) ? points.Select(p => p ?? "0") : Enumerable.Repeat("1", Told(SeriesPart.Values).Count);

    /// <summary>Whether it is new and shows nothing yet: the engine has it say 1 then, as Excel's dialog does, but macros learn of no value.</summary>
    bool IsUntouched => !Series.IsNamed && Series.Categories == null && Series.Literal(SeriesPart.Categories) == null && Series.Literal(SeriesPart.Values) is (true, ["1"]);

    /// <summary>
    /// The values or the categories as Excel tells them (measured: 11, Sources and OddCells). Among the values a text and an error count 0, true counts 1, #N/A and an empty cell nothing. Categories are the
    /// texts the cells show, no more of them than there are values; a series without any has those of the first one.
    /// </summary>
    IReadOnlyList<VbaValue> Told(SeriesPart part)
    {
        if (IsUntouched)
            return [];
        var series = Series;
        var cells = SeriesValues.Of(Sheet, series, part, part == SeriesPart.Categories);
        if (part != SeriesPart.Categories)
            return [.. cells.Select(Counted)];
        var count = Told(SeriesPart.Values).Count;
        if (series.Categories == null && series.Literal(SeriesPart.Categories) == null)
            cells = Chart.Series.FirstOrDefault(s => s.Index != index && (s.Categories != null || s.Literal(SeriesPart.Categories) != null)) is { } other ? SeriesValues.Of(Sheet, other, part, true)
                : [.. Enumerable.Range(1, count).Select(Numbered)];
        return [.. cells.Take(count)];

        static VbaValue Counted(VbaValue value) => value.Kind switch { VbaKind.Boolean => value.ToBoolean() ? 1.0 : 0.0, VbaKind.String => 0.0, _ => value };

        static VbaValue Numbered(int place) => place == 1 ? "1" : (double)place;
    }

    /// <summary>Its name, or the one Excel gives a series without: "Series1".</summary>
    string Shown => Series.IsNamed ? Series.Name is { Length: > 0 } name ? name : Series.NameFormula is { } gone && ChartCells.Of(Sheet, gone) == null ? Book.Culture.ErrorText(CellError.Reference) : "" : (Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Datenreihen" : "Series") + (index + 1).ToString(CultureInfo.InvariantCulture);

    protected override string Named => Shown;

    /// <summary>Whether it is drawn as a line, whose fill and line are those of its markers, too (measured for the line).</summary>
    internal static bool IsLine(ChartKind kind) => kind is >= ChartKind.Line and <= ChartKind.LineMarkersPercent or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers or ChartKind.Radar or ChartKind.RadarMarkers
        or ChartKind.StockHighLowClose or ChartKind.StockOpenHighLowClose;

    protected override IReadOnlyList<ShapeLook> Fills => [Series.Look];

    protected override IReadOnlyList<ShapeLook> Signs => IsLine(Series.Kind) && Series.Marker != MarkerSymbol.None ? [Series.MarkerLook] : [];

    protected override void Mark()
    {
        if (HasSigns)
            Series.Marker = MarkerSymbol.Picture;
    }

    /// <summary>The color of negative columns, as macros tell colors.</summary>
    int Inverse
    {
        get => Series.NegativeColor is { } color ? Colors.Of(Book, color) : 0xFFFFFF;
        set => Series.NegativeColor = Colors.From(value);
    }

    /// <summary>How large the signs of a line are that nobody gave one: Excel tells 9 (measured).</summary>
    internal const int AutomaticSize = 9;

    /// <summary>Of rings only the outermost comes apart.</summary>
    bool IsOutermost => Series.Kind is not (ChartKind.Doughnut or ChartKind.DoughnutExploded) || Chart.Groups.Any(g => g.Series is [.., var last] && last.Index == Series.Index);

    /// <summary>Whether it is drawn with a line that can have signs at its points.</summary>
    bool HasSigns => IsLine(Series.Kind);

    /// <summary>The number of its kind: a line whose signs were taken away is one without (measured).</summary>
    public int Number => ChartChoices.NumberOf((Series.Kind, Series.Marker != MarkerSymbol.None) switch
    {
        (ChartKind.LineMarkers, false) => ChartKind.Line, (ChartKind.LineMarkersStacked, false) => ChartKind.LineStacked, (ChartKind.LineMarkersPercent, false) => ChartKind.LinePercent,
        (ChartKind.ScatterLinesMarkers, false) => ChartKind.ScatterLines, (ChartKind.ScatterSmoothMarkers, false) => ChartKind.ScatterSmooth, (ChartKind.RadarMarkers, false) => ChartKind.Radar,
        var (kind, _) => kind,
    }, Series.Shape);

    /// <summary>How many share the colors of the chart's style.</summary>
    int Count => Chart.AllSeries.Count;

    /// <summary>A line is told as wide as 3 points and its fill as white, everything else by its color and without a line (measured).</summary>
    protected override AutomaticLook Automatic => IsLine(Series.Kind) ? new(null, Tone(index, Count), 3) : new(Tone(index, Count), null);

    protected override XElement? UsualFill => new(Dml.A + "solidFill", StyleColor(index, Count));

    protected override XElement? UsualLine => IsLine(Series.Kind) && Series.Kind is not (ChartKind.Scatter) ? new(Dml.A + "ln", UsualFill) : null;

    LookPlaces MarkerPlaces => new(Book, _ => [Series.MarkerLook.PlaceIn(Book, () => UsualFill, () => new(Dml.A + "ln", UsualFill))]);

    protected override void Remove() => Series.Delete();

    protected override void Clear()
    {
        if (!Chart.Restore(Series.Element))
            base.Clear();
    }

    /// <summary>Does what kinds may forbid that cannot stand beside others.</summary>
    internal static void Combined(Action change)
    {
        try
        {
            change();
        }
        catch (FreeSlate.Xlsx.Charts.UncombinedKindsException)
        {
            throw DrawingErrors.Uncombined();
        }
    }

    void Become(VbaValue number)
    {
        var (kind, shape) = ChartChoices.KindOf(number) ?? throw DrawingErrors.Failed();
        // What cannot stand beside other kinds takes the whole chart along (measured: bubbles, charts in depth, surfaces); only of bubbles some can be balls.
        if ((Whole(kind) || Whole(Series.Kind)) && !(kind is ChartKind.Bubble or ChartKind.Bubble3D && Series.Kind is ChartKind.Bubble or ChartKind.Bubble3D))
            Chart.Kind = kind;
        else
            Combined(() => Series.Kind = kind);
        static bool Whole(ChartKind kind) => ChartGroupObject.TypeOf(kind) is -4098 or -4099 or -4100 or -4101 or -4102 or -4103 || kind is ChartKind.Bubble or ChartKind.Bubble3D;
        if (shape is { } body)
            Series.Shape = body;
    }

    /// <summary>A name: a text, or a cell by "=Data!$B$1". A range gives its text.</summary>
    void Rename(VbaValue value)
    {
        // A series of a pivot table is called as the table has it, whatever a macro says (measured).
        if (Chart.OfTable)
            return;
        var text = value.ToText();
        if (text.Length < 2 || text[0] != '=')
            Series.Name = text;
        else if (text[1] == '"')
            Series.Name = ChartReferences.Unquoted(text[1..]);
        else if (text.LastIndexOf('!') is > 1 and var bang && RangeRef.TryParse(text.AsSpan(bang + 1), out _) && Book.Sheets.All(s => !s.Name.Equals(text[1..bang].Trim('\''), StringComparison.OrdinalIgnoreCase)))
            Series.NameAfter(text[1..]);
        else
            Series.Name = "=" + ChartReferences.Read(Sheet, text);
    }

    /// <summary>Has the series show a range, the cells a text names, or the numbers and texts of an array.</summary>
    void Show(SeriesPart part, VbaValue value)
    {
        var series = Series;
        if (value.AsObject is RangeObject range)
            Refer(ChartReferences.Of(range));
        else if (ChartReferences.Literal(value) is var (points, numbers))
            series.SetValues(numbers || part == SeriesPart.Categories ? points : [.. points.Select(p => p == null || double.TryParse(p, NumberStyles.Float, CultureInfo.InvariantCulture, out _) ? p : "0")], numbers || part != SeriesPart.Categories, part);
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
        // One that takes nothing from cells is told no formula (measured), but those of a pivot table, also of one that is gone.
        if (Pivot.SheetlessCharts.TableOf(series.Holder) == null && !Pivot.PivotCharts.HasLost(series.Holder) && series.NameFormula == null && series.IsNamed && series.Categories == null && series.Values == null && series.Literal(SeriesPart.Categories) != null)
            throw ExcelErrors.CannotGet("Formula", "Series");
        var between = local ? Book.Culture.ListSeparator : ',';
        string Part(SeriesPart part, string? formula)
        {
            if (series.Literal(part) is var (numbers, points))
                return "{" + string.Join(local ? Book.Culture.ArrayColumnSeparator : ',', points.Select(p => p == null ? "#N/A" : numbers ? p : $"\"{p.Replace("\"", "\"\"", StringComparison.Ordinal)}\"")) + "}";
            return formula == null ? "" : ChartReferences.Told(Sheet, formula, style, local)[1..];
        }
        var name = series.NameFormula is { } cell ? ChartReferences.Told(Sheet, cell, style, local)[1..] : series.Name.Length > 0 ? $"\"{series.Name.Replace("\"", "\"\"", StringComparison.Ordinal)}\"" : "";
        var parts = new List<string> { name, Part(SeriesPart.Categories, series.Categories), IsUntouched ? "" : Part(SeriesPart.Values, series.Values), (Rank + 1).ToString(CultureInfo.InvariantCulture) };
        if (series.Kind is ChartKind.Bubble or ChartKind.Bubble3D)
            parts.Add(series.Sizes != null ? Part(SeriesPart.Sizes, series.Sizes) : "{" + string.Join(local ? Book.Culture.ArrayColumnSeparator : ',', SizesSaid) + "}");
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
            Series.Unname();
        if (parts.Count > 4 && parts[4].Length > 0)
            Show(SeriesPart.Sizes, parts[4]);
        if (parts.Count > 3 && int.TryParse(parts[3], NumberStyles.Integer, CultureInfo.InvariantCulture, out var place) && place - 1 != Rank)
        {
            var (all, beside) = (Chart.AllSeries.Where(s => s.Index != index).ToList(), Beside.Select(s => s.Index).ToHashSet());
            MoveTo(place < 1 || place > all.Count + 1 ? -1 : all.Take(place - 1).Count(s => beside.Contains(s.Index)));
        }
    }

    /// <summary>Describes the signs at the points of lines, which a series and a point have alike.</summary>
    internal static void DescribeMarks<T>(VbaTypeBuilder<T> t, Func<T, MarkerSymbol> read, Action<T, MarkerSymbol> write, Func<T, int> size, Action<T, int> resize, Func<T, LookPlaces> places, Func<T, XElement?> said) where T : ChartPiece
    {
        t.Property("MarkerStyle As XlMarkerStyle", o => ChartChoices.Markers.Of(read(o)), (o, value) => write(o, ChartChoices.Markers.Get(value, "MarkerStyle", o.Type.Name)));
        t.Property("MarkerSize As Long", o => size(o), (o, value) => resize(o, value.ToInt32() is >= 2 and <= 72 and var points ? points : throw DrawingErrors.Failed()));
        foreach (var (name, member, lined) in new[] { ("MarkerBackgroundColor As Long", "Color", false), ("MarkerBackgroundColorIndex As XlColorIndex", "ColorIndex", false), ("MarkerForegroundColor As Long", "Color", true),
            ("MarkerForegroundColorIndex As XlColorIndex", "ColorIndex", true) })
        {
            VbaObject Look(T o) => lined ? new DrawnBorderObject(o, places(o), true) : new DrawnInteriorObject(o, places(o));
            t.Property(name, o =>
            {
                var there = places(o);
                // Colors nobody chose are told as -1, by their index as 2; none as -2 (measured).
                if (Dml.Fill(lined ? said(o)?.Element(Dml.A + "ln") : said(o)) == null)
                    return member == "Color" ? -1 : 2;
                return member == "Color" && Look(o).Call("ColorIndex").ToInt32() == Colors.None ? LookPart.MixedChoice : Look(o).Call(member);
            }, (o, value) => Look(o).Let(member, value));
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

    /// <summary>The slice of a pie that stands for those in a second plot is a point as well, the last.</summary>
    int Count => SeriesValues.Of(Sheet, series.Series, SeriesPart.Values).Count + (series.Series.Kind is ChartKind.PieOfPie or ChartKind.BarOfPie ? 1 : 0);

    VbaValue Find(VbaValue index) => index.ToInt32() is >= 1 and var place && place <= Math.Max(Count, 1) ? new PointObject(series, place - 1) : throw ExcelErrors.CannotGet("Points", "Series");

    public static VbaValue Of(SeriesObject series, VbaArguments a)
    {
        // The series of a surface have no points (measured).
        if (series.Series.Kind is >= ChartKind.Surface and <= ChartKind.ContourWireframe)
            throw DrawingErrors.Failed();
        return new PointsObject(series) is var all && a.Has(0) ? all.Find(a[0]) : all;
    }

    public override VbaObject? Parent => series;

    public override VbaType Type => Described;
}

/// <summary>Point: a point of a series, a column, a slice of a pie.</summary>
sealed class PointObject(SeriesObject series, int index) : ChartPiece(series.Holder)
{
    internal override (int Element, int First, int Second)? Picked => (3, series.Series.Index + 1, index + 1);

    /// <summary>
    /// Where the chart draws the point: a column, a bubble or a solid body the box around it, the place of a point on a line or in a net, of an area from its edge down to its foot, of a slice the
    /// rectangle around its corners. Slices in three dimensions tell the corner of the chart (all measured in Excel).
    /// </summary>
    (double Left, double Top, double Width, double Height) Box
    {
        get
        {
            if (Sort is ChartKind.Pie3D or ChartKind.Pie3DExploded)
                return (-Inset, -Inset, 0, 0);
            if (Drawn.Slice is not { } slice)
                return Drawn is { Told: { } told } ? (told.Left - Inset, told.Top - Inset, told.Right - told.Left, told.Bottom - told.Top) : (Drawn.Left - Inset, Drawn.Top - Inset, Drawn.Width, Drawn.Height);
            List<(double X, double Y)> ends = slice.Count > 6 ? [slice[0], slice[2], slice[6], slice[8]] : [slice[0], slice[2], slice[4]];
            var (left, top) = (ends.Min(p => p.X), ends.Min(p => p.Y));
            return (left - Inset, top - Inset, ends.Max(p => p.X) - left, ends.Max(p => p.Y) - top);
        }
    }

    ChartKind Sort => series.Series.Kind;

    /// <summary>The point as the chart draws it.</summary>
    ChartPart Drawn => Laid(ChartPartKind.Series, null, series.Series, index) ?? throw ExcelErrors.CannotGet("Left", "Point");

    public static readonly VbaType Described = VbaType.Of<PointObject>("Point", t =>
    {
        DescribePiece(t, Has.Name | Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete | Has.Properties);
        SeriesObject.DescribeMarks(t, o => o.HasSigns ? o.Point.Marker : o.Series.SetAside.GetValueOrDefault(o.Sign) as MarkerSymbol? ?? MarkerSymbol.None, (o, v) =>
        {
            // Excel keeps the sign of any point, of columns as well (measured).
            if (o.HasSigns)
                o.Point.Marker = v;
            else
                o.Series.SetAside[o.Sign] = v;
        }, o => o.HasSigns && o.Point.Marker == MarkerSymbol.Automatic ? SeriesObject.AutomaticSize : o.Point.MarkerSize, (o, v) => o.Point.MarkerSize = v, o => new LookPlaces(o.Book, _ => [o.Point.MarkerLook.PlaceIn(o.Book)]), o => o.Point.MarkerSaid);
        t.Property("Explosion As Long", o => o.Point.Explosion, (o, value) =>
        {
            var percent = value.ToInt32() is >= 0 and <= 400 and var said ? said : throw ExcelErrors.CannotSet("Explosion", "Point");
            // Points of other kinds take it and forget it (measured).
            if (SeriesObject.HasShares(o.Series.Series.Kind))
                o.Point.Explosion = percent;
        });
        t.Property("InvertIfNegative As Boolean", o => o.Series.Series.InvertsNegative, (o, value) => o.Series.Series.InvertsNegative = value.ToBoolean());
        t.Property("SecondaryPlot As Boolean", o => SeriesObject.HasShares(o.Sort) ? o.Point.InSecondPlot : throw ExcelErrors.CannotGet("SecondaryPlot", "Point"), (o, value) => o.Point.InSecondPlot = value.ToBoolean());
        SeriesObject.DescribeLabels(t, o => o.Series.Series.Kind, o => o.Point.Label, (o, labels) => o.Point.Label = labels);
        t.Property("HasDataLabel As Boolean", o => o.Point.Label != null, (o, value) => o.Point.Label = value.ToBoolean() ? o.Point.Label ?? o.Series.Series.Labels ?? new DataLabels() : null);
        t.Get("DataLabel As DataLabel", o => o.Point.Label != null ? new PointLabelObject(o.Series, o.Index) : throw DrawingErrors.Failed());
        SeriesObject.DescribePictures(t, o => o.Point.Look);
        t.Property("Has3DEffect As Boolean", o => o.Series.Call("Has3DEffect"), (o, value) => o.Series.Let("Has3DEffect", value));
        foreach (var side in new[] { "Sides", "Front", "End" })
            t.Property($"ApplyPictTo{side} As Boolean", _ => throw ExcelErrors.NotForIt(), (_, _) => throw ExcelErrors.NotForIt());
        t.Property("IsTotal As Boolean", o => NewerSettings.Of(o.Chart, ChartKind.Waterfall) != null ? o.Point.IsTotal : throw NewerSettings.NotOfThis(o.Chart), (o, value) =>
            o.Point.IsTotal = NewerSettings.Of(o.Chart, ChartKind.Waterfall) != null ? value.ToBoolean() : throw NewerSettings.NotOfThis(o.Chart));
        t.Get("Left As Double", o => o.Box.Left);
        t.Get("Top As Double", o => o.Box.Top);
        t.Get("Width As Double", o => o.Box.Width);
        t.Get("Height As Double", o => o.Box.Height);
        t.Method("PieSliceLocation(loc As XlPieSliceLocation, [Index As XlPieSliceIndex = 2]) As Double", (o, a) =>
        {
            if (o.Sort is not (>= ChartKind.Pie and <= ChartKind.DoughnutExploded))
                throw ExcelErrors.Failed();
            // The bars beside a pie are no slices, and only a ring has an inner edge; slices in three dimensions are told some six points further left and up (measured).
            var place = o.Drawn.Slice?.ElementAtOrDefault(a.Whole(1, 2) - 1) is { } at && at != default ? at : throw ExcelErrors.Invalid();
            var beyond = o.Sort is ChartKind.Pie3D or ChartKind.Pie3DExploded;
            return a[0].ToInt32() switch { 1 => place.X - (beyond ? 10 : Inset), 2 => place.Y - (beyond ? 9.5 : Inset), _ => throw ExcelErrors.Invalid() };
        });
        t.Method("Copy", async (o, _) => await DrawingClips.CopyAsync(o.Excel, o.Holder.Drawings, false));
        t.Method("Paste As Variant", o =>
        {
            o.PastePicture();
            return (VbaValue)true;
        });
        t.Inherits(Shared);
    });

    SeriesObject Series => series;

    int Index => index;

    ChartPoint Point => series.Series.Point(index);

    public override object Identity => (series.Identity, index);

    public override VbaObject? Parent => series;

    protected override string Named => $"S{series.Call("PlotOrder").ToInt32().ToString(CultureInfo.InvariantCulture)}P{(index + 1).ToString(CultureInfo.InvariantCulture)}";

    bool HasSigns => SeriesObject.IsLine(series.Series.Kind);

    /// <summary>What its sign is remembered by where the file has no place for it.</summary>
    string Sign => "Sign" + index.ToString(CultureInfo.InvariantCulture);

    protected override IReadOnlyList<ShapeLook> Fills => [Point.Look];

    protected override IReadOnlyList<ShapeLook> Signs => HasSigns && Point.Marker != MarkerSymbol.None ? [Point.MarkerLook] : [];

    protected override FormatPlace? Beneath => series.Series.Look.PlaceIn(Book);

    protected override AutomaticLook Automatic => HasSigns ? new(null, Tone(Turn, Turns), 3) : new(Tone(Turn, Turns), null);

    /// <summary>The place among the colors of the chart's style, and how many share them: the slices of a pie, else the series.</summary>
    int Turn => IsSlice ? index : series.Series.Index;

    int Turns => IsSlice ? SeriesValues.Of(Sheet, series.Series, SeriesPart.Values).Count : Chart.AllSeries.Count;

    bool IsSlice => series.Series.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded;

    /// <summary>A point nothing is said of looks as its series, and in a pie each has a color of its own.</summary>
    protected override XElement? UsualFill => new FillFormat(series.Series.Look.PlaceIn(Book)).Said is { } own ? own
        : new(Dml.A + "solidFill", StyleColor(Turn, Turns));

    protected override XElement? UsualLine => new LineFormat(series.Series.Look.PlaceIn(Book)).Said;

    protected override void Remove() => throw ExcelErrors.MethodFailed("Delete", "Point");

    protected override void Clear()
    {
        if (Point.Said is not { } said || !Chart.Restore(said))
            base.Clear();
    }

    public override VbaType Type => Described;
}
