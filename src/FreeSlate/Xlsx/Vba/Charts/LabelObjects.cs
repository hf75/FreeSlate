using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

sealed partial class SeriesObject
{
    const string Labelling = "[Type As XlDataLabelsType = 2], [LegendKey], [AutoText], [HasLeaderLines]";

    /// <summary>Describes how labels are put at the points, which a series, a point and a whole chart have alike.</summary>
    internal static void DescribeLabels<T>(VbaTypeBuilder<T> t, Func<T, DataLabels?> read, Action<T, DataLabels?> write) where T : VbaObject
    {
        t.Method($"ApplyDataLabels({Labelling}, [ShowSeriesName], [ShowCategoryName], [ShowValue], [ShowPercentage], [ShowBubbleSize], [Separator])", (o, a) => write(o, Labelled(read(o), a)));
        t.Method($"_ApplyDataLabels({Labelling})", (o, a) => write(o, Labelled(read(o), a)));
    }

    /// <summary>What the arguments of ApplyDataLabels say: a kind of labels (XlDataLabelsType), and each of their parts beside it.</summary>
    internal static DataLabels? Labelled(DataLabels? before, VbaArguments a)
    {
        var kind = a.Whole(0, 2);
        if (kind == -4142)
            return null;
        var labels = (before ?? new DataLabels()) with
        {
            Value = kind is 2 or 6,
            Percent = kind is 3 or 5,
            Category = kind is 4 or 5,
            BubbleSize = kind == 6,
            Series = false,
            LegendKey = a.Flag(1, false),
        };
        if (kind == 6)
            labels = labels with { Value = false };
        if (a.Count > 4)
        {
            labels = labels with
            {
                Series = a.Flag(4, labels.Series), Category = a.Flag(5, labels.Category), Value = a.Flag(6, labels.Value), Percent = a.Flag(7, labels.Percent), BubbleSize = a.Flag(8, labels.BubbleSize),
                Separator = a.Has(9) && a[9].IsText ? a[9].ToText() : labels.Separator,
            };
        }
        return labels;
    }

    /// <summary>Describes what the labels of a series and that of a point have alike.</summary>
    internal static void DescribeLabel<T>(VbaTypeBuilder<T> t, Func<T, DataLabels> read, Action<T, DataLabels> write, Func<T, string> linked) where T : VbaObject
    {
        Shows("ShowValue", l => l.Value, (l, on) => l with { Value = on });
        Shows("ShowCategoryName", l => l.Category, (l, on) => l with { Category = on });
        Shows("ShowSeriesName", l => l.Series, (l, on) => l with { Series = on });
        Shows("ShowPercentage", l => l.Percent, (l, on) => l with { Percent = on });
        Shows("ShowBubbleSize", l => l.BubbleSize, (l, on) => l with { BubbleSize = on });
        Shows("ShowLegendKey", l => l.LegendKey, (l, on) => l with { LegendKey = on });
        t.Property("Separator", o => read(o).Separator is { } text ? text : 1, (o, value) => write(o, read(o) with { Separator = value.IsText ? value.ToText() : null }));
        t.Property("Position As XlDataLabelPosition", o => ChartChoices.LabelPlaces.Of(read(o).Position), (o, value) => write(o, read(o) with { Position = ChartChoices.LabelPlaces.Get(value, "Position", o.Type.Name) }));
        t.Property("NumberFormat As String", o => read(o).NumberFormat ?? linked(o), (o, value) => write(o, read(o) with { NumberFormat = value.ToText() }));
        t.Property("NumberFormatLocal", o => NumberFormat.ToLocal(read(o).NumberFormat ?? linked(o), ((SheetPart)(object)o).Book.Culture), (o, value) =>
            write(o, read(o) with { NumberFormat = NumberFormat.FromLocal(value.ToText(), ((SheetPart)(object)o).Book.Culture) ?? throw ExcelErrors.CannotSet("NumberFormatLocal", o.Type.Name) }));
        t.Property("NumberFormatLinked As Boolean", o => read(o).NumberFormat == null, (o, value) => write(o, read(o) with { NumberFormat = value.ToBoolean() ? null : read(o).NumberFormat ?? linked(o) }));
        t.Property("Type", o => read(o) switch { { Percent: true, Category: true } => 5, { Percent: true } => 3, { BubbleSize: true } => 6, { Category: true, Value: false } => 4, { Value: true } => 2, _ => -4142 }, (o, value) =>
            write(o, read(o) with { Value = value.ToInt32() is 2 or 1, Percent = value.ToInt32() is 3 or 5, Category = value.ToInt32() is 4 or 5, BubbleSize = value.ToInt32() == 6 }));

        void Shows(string name, Func<DataLabels, bool> get, Func<DataLabels, bool, DataLabels> set) => t.Property(name + " As Boolean", o => get(read(o)), (o, value) => write(o, set(read(o), value.ToBoolean())));
    }
}

/// <summary>DataLabels: the labels at the points of a series.</summary>
sealed class DataLabelsObject(SeriesObject series) : ChartPiece(series.Holder)
{
    public static readonly VbaType Described = VbaType.Of<DataLabelsObject>("DataLabels", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        SeriesObject.DescribeLabel(t, o => o.Labels, (o, labels) => o.Series.Labels = labels, o => SeriesValues.FormatOf(o.Sheet, o.Series, SeriesPart.Values));
        t.Collection<DataLabelsObject>("DataLabel", o => SeriesValues.Of(o.Sheet, o.Series, SeriesPart.Values).Count, (o, index) => o.Find(index));
        t.Property("AutoText As Boolean", _ => true, (_, _) => { });
        t.Property("Orientation", o => o.Series.LabelText.Stacked ? -4166 : o.Series.LabelText.Rotation switch { null => -4105, 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) =>
            ChartReferences.Turn(o.Series.LabelText, value, "DataLabels"));
        t.Property("ShowRange As Boolean", o => o.Series.LabelCells != null, (o, value) =>
        {
            if (!value.ToBoolean())
                o.Series.LabelCells = null;
            else if (o.Series.LabelCells == null)
                throw ExcelErrors.NotDone("ShowRange before the cells of the labels are said (Format.TextFrame2.TextRange.InsertChartField)");
        });
        t.Refused("Propagate", "is not done here");
        t.Kept("HorizontalAlignment", -4108);
        t.Kept("VerticalAlignment", -4108);
        t.Kept("ReadingOrder As Long", -5002);
        t.Inherits(Shared);
    });

    ChartSeries Series => series.Series;

    DataLabels Labels => Series.Labels ?? throw ExcelErrors.CannotGet("DataLabels", "Series");

    public override VbaObject? Parent => series;

    protected override string Named => "Data Labels";

    protected override IReadOnlyList<ShapeLook> Fills => [Series.LabelLook];

    protected override IReadOnlyList<DrawingText> Texts => [Series.LabelText.TextIn(Book, 10)];

    protected override void Remove() => Series.Labels = null;

    VbaValue Find(VbaValue index) => index.ToInt32() is >= 1 and var place ? new PointLabelObject(series, place - 1) : throw ExcelErrors.CannotGet("DataLabels", "Series");

    /// <summary>What a series gives for "DataLabels" and "DataLabels(1)": labels it has not are an error only when something is asked of them.</summary>
    public static VbaValue Of(SeriesObject series, VbaArguments a) => new DataLabelsObject(series) is var all && a.Has(0) ? all.Find(a[0]) : series.Series.Labels != null ? all : throw ExcelErrors.MethodFailed("DataLabels", "Series");

    public override VbaType Type => Described;
}

/// <summary>
/// DataLabel: the label at a point, or what a trend line says of itself. Both are of one type, for members of a variable declared with it are bound to the type before anybody knows which one it holds.
/// </summary>
abstract class DataLabelObject(ChartObject chart) : ChartWords(chart)
{
    public static readonly VbaType Described = VbaType.Of<DataLabelObject>("DataLabel", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        SeriesObject.DescribeLabel(t, o => o.Shown, (o, labels) => o.Shown = labels, o => o.Linked);
        DescribeWords(t);
        t.Property("AutoText As Boolean", o => o.IsAutomatic, (o, value) => o.IsAutomatic = value.ToBoolean());
        t.Property("ShowRange As Boolean", o => o.ShowsRange, (o, value) => o.ShowsRange = value.ToBoolean());
        t.Property("Width As Double", o => o.Extent.Width, (_, _) => throw ExcelErrors.NotDone("the size of a label"));
        t.Property("Height As Double", o => o.Extent.Height, (_, _) => throw ExcelErrors.NotDone("the size of a label"));
        t.Get("_Width As Double", o => o.Extent.Width);
        t.Get("_Height As Double", o => o.Extent.Height);
        t.Inherits(Shared);
    });

    /// <summary>The parts it shows, its number format, its place at the point.</summary>
    protected abstract DataLabels Shown { get; set; }

    /// <summary>The number format it has from the cells.</summary>
    protected abstract string Linked { get; }

    /// <summary>Whether it shows its parts, no text of its own.</summary>
    protected abstract bool IsAutomatic { get; set; }

    /// <summary>Whether it shows the text of a cell of its own.</summary>
    protected abstract bool ShowsRange { get; set; }

    public override VbaType Type => Described;
}

/// <summary>The label at a point.</summary>
sealed class PointLabelObject(SeriesObject series, int index) : DataLabelObject(series.Holder)
{
    protected override DataLabels Shown { get => Point.Label ?? series.Series.Labels ?? new DataLabels(); set => Point.Label = value; }

    protected override string Linked => SeriesValues.FormatOf(Sheet, series.Series, SeriesPart.Values);

    protected override bool IsAutomatic
    {
        get => Point.Caption == null;
        set
        {
            if (value)
                Point.Caption = null;
        }
    }

    protected override bool ShowsRange { get => series.Series.LabelCells != null; set => series.Call("DataLabels").AsObject!.Let("ShowRange", value); }

    ChartPoint Point => series.Series.Point(index);

    public override object Identity => (series.Identity, index, nameof(PointLabelObject));

    public override VbaObject? Parent => new PointObject(series, index);

    protected override string Named => $"Text S{(series.Series.Index + 1).ToString(CultureInfo.InvariantCulture)}P{(index + 1).ToString(CultureInfo.InvariantCulture)}";

    /// <summary>What the label shows: a text of its own, or the parts that are switched on.</summary>
    protected override string Text
    {
        get
        {
            if (Point.Caption is { } own)
                return own;
            var labels = Point.Label ?? series.Series.Labels ?? throw ExcelErrors.Failed();
            var parts = new List<string>();
            string At(SeriesPart part) => SeriesValues.Of(Sheet, series.Series, part) is var all && index < all.Count ? Formatted(all[index], part) : "";
            if (labels.Series)
                parts.Add(series.Series.Name);
            if (labels.Category)
                parts.Add(At(SeriesPart.Categories));
            if (labels.Value)
                parts.Add(At(SeriesPart.Values));
            if (labels.BubbleSize)
                parts.Add(At(SeriesPart.Sizes));
            if (labels.Percent)
            {
                var all = SeriesValues.Numbers(Sheet, series.Series, SeriesPart.Values);
                var whole = all.Sum(v => Math.Abs(v ?? 0));
                parts.Add(((int)Math.Round(whole > 0 && index < all.Count ? Math.Abs(all[index] ?? 0) / whole * 100 : 0)).ToString(CultureInfo.InvariantCulture) + "%");
            }
            return string.Join(labels.Separator ?? Book.Culture.ListSeparator + " ", parts);

            string Formatted(VbaValue value, SeriesPart part) => value.IsEmpty ? "" : value.IsText ? value.ToText()
                : NumberFormat.Parse(labels.NumberFormat ?? SeriesValues.FormatOf(Sheet, series.Series, part)).Format(value.ToDouble(), Book.Culture).Text;
        }
        set => Point.Caption = value;
    }

    protected override string? Formula { get => Point.CaptionFormula; set => Point.CaptionFormula = value; }

    protected override ChartText Letters => Point.LabelText;

    protected override IReadOnlyList<ShapeLook> Fills => [Point.LabelLook];

    protected override void Remove() => Point.Label = null;
}

/// <summary>Trendlines: the lines that show where the values of a series tend to.</summary>
sealed class TrendlinesObject(SeriesObject series) : SheetPart(series.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<TrendlinesObject>("Trendlines", t =>
    {
        t.Collection<TrendlinesObject>("Trendline", o => o.Series.Trendlines.Count, (o, index) => o.Find(index));
        t.Method("Add([Type As XlTrendlineType = -4132], [Order], [Period], [Forward], [Backward], [Intercept], [DisplayEquation], [DisplayRSquared], [Name]) As Trendline", (o, a) =>
        {
            var kind = ChartChoices.Trends.TryGet(a.Whole(0, -4132), out var given) ? given : throw ExcelErrors.MethodFailed("Add", "Trendlines");
            o.Series.AddTrendline(new Trendline(kind, kind == TrendlineKind.MovingAverage ? a.Whole(2, 2) : a.Whole(1, 2))
            {
                Forward = a.Number(3, 0), Backward = a.Number(4, 0), Intercept = a.Has(5) ? a.Number(5, 0) : null, ShowEquation = a.Flag(6, false), ShowRSquared = a.Flag(7, false), Name = a.Text(8),
            });
            return new TrendlineObject(o.Owner, o.Series.Trendlines.Count - 1);
        });
        t.Inherits(Shared);
    });

    SeriesObject Owner => series;

    ChartSeries Series => series.Series;

    VbaValue Find(VbaValue index) => ArgumentReading.Place(index, Series.Trendlines.Count, i => new TrendlineObject(series, i).Shown) is >= 0 and var place ? new TrendlineObject(series, place) : throw ExcelErrors.CannotGet("Trendlines", "Series");

    public static VbaValue Of(SeriesObject series, VbaArguments a) => new TrendlinesObject(series) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => series;

    public override VbaType Type => Described;
}

/// <summary>Trendline: a line that shows where the values of a series tend to.</summary>
sealed class TrendlineObject(SeriesObject series, int index) : ChartPiece(series.Holder)
{
    public static readonly VbaType Described = VbaType.Of<TrendlineObject>("Trendline", t =>
    {
        DescribePiece(t, Has.Border | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Get("Index As Long", o => o.Place + 1);
        t.Property("Name As String", o => o.Shown, (o, value) => o.Line = o.Line with { Name = value.ToText() });
        t.Property("NameIsAuto As Boolean", o => o.Line.Name == null, (o, value) => o.Line = o.Line with { Name = value.ToBoolean() ? null : o.Shown });
        t.Property("Type As XlTrendlineType", o => ChartChoices.Trends.Of(o.Line.Kind), (o, value) => o.Line = o.Line with { Kind = ChartChoices.Trends.Get(value, "Type", "Trendline") });
        t.Property("Order As Long", o => o.Line.Kind == TrendlineKind.Polynomial ? o.Line.Order : throw ExcelErrors.CannotGet("Order", "Trendline"), (o, value) => o.Line = o.Line with { Kind = TrendlineKind.Polynomial, Order = value.ToInt32() });
        t.Property("Period As Long", o => o.Line.Kind == TrendlineKind.MovingAverage ? o.Line.Order : throw ExcelErrors.CannotGet("Period", "Trendline"), (o, value) => o.Line = o.Line with { Kind = TrendlineKind.MovingAverage, Order = value.ToInt32() });
        t.Property("Forward2 As Double", o => o.Line.Forward, (o, value) => o.Line = o.Line with { Forward = value.ToDouble() });
        t.Property("Backward2 As Double", o => o.Line.Backward, (o, value) => o.Line = o.Line with { Backward = value.ToDouble() });
        t.Property("Forward As Long", o => (int)Math.Round(o.Line.Forward), (o, value) => o.Line = o.Line with { Forward = value.ToInt32() });
        t.Property("Backward As Long", o => (int)Math.Round(o.Line.Backward), (o, value) => o.Line = o.Line with { Backward = value.ToInt32() });
        t.Property("Intercept As Double", o => o.Line.Intercept ?? 0, (o, value) => o.Line = o.Line with { Intercept = value.ToDouble() });
        t.Property("InterceptIsAuto As Boolean", o => o.Line.Intercept == null, (o, value) => o.Line = o.Line with { Intercept = value.ToBoolean() ? null : o.Line.Intercept ?? 0 });
        t.Property("DisplayEquation As Boolean", o => o.Line.ShowEquation, (o, value) => o.Line = o.Line with { ShowEquation = value.ToBoolean() });
        t.Property("DisplayRSquared As Boolean", o => o.Line.ShowRSquared, (o, value) => o.Line = o.Line with { ShowRSquared = value.ToBoolean() });
        t.Get("DataLabel As DataLabel", o => o.Line.ShowEquation || o.Line.ShowRSquared ? new TrendLabelObject(o) : throw ExcelErrors.CannotGet("DataLabel", "Trendline"));
        t.Inherits(Shared);
    });

    int Place => index;

    public ChartSeries Series => series.Series;

    public int Index => index;

    Trendline Line
    {
        get => index < Series.Trendlines.Count ? Series.Trendlines[index] : throw ExcelErrors.Deleted();
        set => Series.SetTrendline(index, value);
    }

    /// <summary>The name in the legend: its own, or the kind with that of the series: "Linear (North)".</summary>
    public string Shown
    {
        get
        {
            var german = Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
            var line = Line;
            if (line.Name is { } own)
                return own;
            var kind = line.Kind switch
            {
                TrendlineKind.Exponential => german ? "Exponentiell" : "Expon.",
                TrendlineKind.Logarithmic => german ? "Logarithmisch" : "Log.",
                TrendlineKind.Polynomial => german ? "Polynomisch" : "Poly.",
                TrendlineKind.Power => german ? "Potenz" : "Power",
                TrendlineKind.MovingAverage => line.Order.ToString(CultureInfo.InvariantCulture) + (german ? " Per. Gleitender Durchschnitt" : " per. Mov. Avg."),
                _ => "Linear",
            };
            return $"{kind} ({series.Call("Name").ToText()})";
        }
    }

    public override object Identity => (series.Identity, index, nameof(TrendlineObject));

    public override VbaObject? Parent => series;

    protected override string Named => Shown;

    protected override IReadOnlyList<ShapeLook> Fills => [Series.TrendlineLook(index)];

    protected override void Remove() => Series.DeleteTrendline(index);

    public override VbaType Type => Described;
}

/// <summary>The label of a trend line: its equation and how well it fits. Both are worked out where the chart is drawn, so a macro can neither read nor set them here.</summary>
sealed class TrendLabelObject(TrendlineObject line) : DataLabelObject(line.Holder)
{
    public override VbaObject? Parent => line;

    protected override string Named => "Trendline Label";

    protected override string Text { get => throw NotKnown(); set => throw NotKnown(); }

    protected override string? Formula { get => throw NotKnown(); set => throw NotKnown(); }

    protected override ChartText Letters => line.Series.TrendlineText(line.Index);

    // Its text is not known, so it is not written out when single letters change.
    protected override IReadOnlyList<DrawingText> Texts => [Letters.TextIn(Book, Size)];

    protected override IReadOnlyList<ShapeLook> Fills => [];

    protected override DataLabels Shown { get => throw NotKnown(); set => throw NotKnown(); }

    protected override string Linked => throw NotKnown();

    protected override bool IsAutomatic { get => true; set { } }

    protected override bool ShowsRange { get => false; set => throw NotKnown(); }

    protected override void Remove()
    {
        line.Let("DisplayEquation", false);
        line.Let("DisplayRSquared", false);
    }

    static VbaException NotKnown() => ExcelErrors.NotDone("the equation at a trend line, which is worked out where the chart is drawn");
}

/// <summary>ErrorBars: how far the values of a series may be off.</summary>
sealed class ErrorBarsObject(SeriesObject series) : ChartPiece(series.Holder)
{
    public static readonly VbaType Described = VbaType.Of<ErrorBarsObject>("ErrorBars", t =>
    {
        DescribePiece(t, Has.Name | Has.Border | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Property("EndStyle As XlEndStyleCap", o => (o.Series.ErrorBars ?? o.Series.HorizontalErrorBars ?? throw ExcelErrors.Failed()).Cap ? 1 : 2, (o, value) =>
        {
            var cap = value.ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.CannotSet("EndStyle", "ErrorBars") };
            if (o.Series.ErrorBars is { } upright)
                o.Series.ErrorBars = upright with { Cap = cap };
            if (o.Series.HorizontalErrorBars is { } across)
                o.Series.HorizontalErrorBars = across with { Cap = cap };
        });
        t.Inherits(Shared);
    });

    ChartSeries Series => series.Series;

    public override VbaObject? Parent => series;

    protected override string Named => "Error Bars";

    protected override IReadOnlyList<ShapeLook> Fills => [.. new[] { Series.ErrorBars != null ? Series.ErrorBarLook : null, Series.HorizontalErrorBars != null ? Series.HorizontalErrorBarLook : null }.OfType<ShapeLook>()];

    protected override void Remove()
    {
        Series.ErrorBars = null;
        if (Series.HorizontalErrorBars != null)
            Series.HorizontalErrorBars = null;
    }

    /// <summary>Series.ErrorBar(Direction, Include, Type, Amount, MinusValues).</summary>
    public static VbaValue Make(SeriesObject series, VbaArguments a)
    {
        var across = a[0].ToInt32() switch { 1 => false, -4168 => true, _ => throw ExcelErrors.MethodFailed("ErrorBar", "Series") };
        var include = a[1].ToInt32();
        var amount = ChartChoices.Amounts.TryGet(a[2], out var given) ? given : throw ExcelErrors.MethodFailed("ErrorBar", "Series");
        ErrorBars? bars = include switch
        {
            -4142 => null,
            1 or 2 or 3 => new ErrorBars(amount, amount == ErrorAmount.Custom ? 0 : a.Has(3) ? a[3].ToDouble() : 1)
            {
                Plus = include != 3, Minus = include != 2,
                PlusValues = amount == ErrorAmount.Custom && a.Has(3) ? Said(a[3]) : null,
                MinusValues = amount == ErrorAmount.Custom ? a.Has(4) ? Said(a[4]) : a.Has(3) && include == 3 ? Said(a[3]) : null : null,
            },
            _ => throw ExcelErrors.MethodFailed("ErrorBar", "Series"),
        };
        if (across)
            series.Series.HorizontalErrorBars = bars;
        else
            series.Series.ErrorBars = bars;
        return true;

        string Said(VbaValue value)
        {
            if (value.AsObject is RangeObject range)
                return ChartReferences.Of(range);
            if (ChartReferences.Literal(value) is var (points, _))
                return "{" + string.Join(",", points.Select(p => p ?? "0")) + "}";
            return value.IsText ? ChartReferences.Read(series.Sheet, value.ToText()) : "{" + value.ToDouble().ToString("R", CultureInfo.InvariantCulture) + "}";
        }
    }

    public override VbaType Type => Described;
}
