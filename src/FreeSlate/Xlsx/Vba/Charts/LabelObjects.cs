using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

sealed partial class SeriesObject
{
    const string Labelling = "[Type As XlDataLabelsType = 2], [LegendKey], [AutoText], [HasLeaderLines]";

    /// <summary>Describes how labels are put at the points, which a series, a point and a whole chart have alike.</summary>
    /// <param name="whole">Whether it is a chart that gets them: one whose kind has no shares gets no labels that tell them then, but does not fail (measured).</param>
    internal static void DescribeLabels<T>(VbaTypeBuilder<T> t, Func<T, ChartKind> sort, Func<T, DataLabels?> read, Action<T, DataLabels?> write, bool whole = false) where T : VbaObject
    {
        t.Method($"ApplyDataLabels({Labelling}, [ShowSeriesName], [ShowCategoryName], [ShowValue], [ShowPercentage], [ShowBubbleSize], [Separator])", (o, a) => Apply(o, a));
        t.Method($"_ApplyDataLabels({Labelling})", (o, a) => Apply(o, a));

        void Apply(T o, VbaArguments a)
        {
            if (!whole || a.Whole(0, 2) is not (3 or 5) || HasShares(sort(o)))
                write(o, Labelled(sort(o), read(o), a));
        }
    }

    /// <summary>Whether its labels can tell shares of the whole.</summary>
    internal static bool HasShares(ChartKind kind) => kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded;

    /// <summary>Where a chart puts labels by itself, as XlDataLabelPosition, and where they can be put (measured for ten kinds).</summary>
    internal static (int Usual, int[] Others) LabelPlacesOf(ChartKind kind) => ChartGroupObject.TypeOf(kind) switch
    {
        2 or 3 => ChartGroupObject.IsStacked(kind) || ChartGroupObject.IsPercent(kind) ? (-4108, [-4108, 3, 4]) : (2, [-4108, 2, 3, 4]),
        4 or -4169 => (-4152, [-4152, -4131, -4108, 0, 1]),
        _ when kind is >= ChartKind.StockHighLowClose and <= ChartKind.StockOpenHighLowClose => (-4152, [-4152, -4131, -4108, 0, 1]),
        5 or -4102 => (5, [-4108, 2, 3, 5]),
        1 or -4098 or -4120 => (-4108, []),
        -4101 => (-4152, []),
        _ => (2, []),
    };

    /// <summary>What the arguments of ApplyDataLabels say: a kind of labels (XlDataLabelsType), and each of their parts beside it.</summary>
    internal static DataLabels? Labelled(ChartKind sort, DataLabels? before, VbaArguments a)
    {
        var kind = a.Whole(0, 2);
        if (kind == -4142)
            return null;
        if (kind is 3 or 5 && !HasShares(sort))
            throw ExcelErrors.MethodFailed("ApplyDataLabels", "Series");
        // The sizes of bubbles are the values of other kinds.
        if (kind == 6 && sort is not (ChartKind.Bubble or ChartKind.Bubble3D))
            kind = 2;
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
        if (a.Count > 7 && a.Flag(7, false) && !HasShares(sort))
            throw ExcelErrors.MethodFailed("ApplyDataLabels", "Series");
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
    /// <param name="moved">Whether a label was moved by hand, which is a place of its own (measured: xlLabelPositionCustom); null where that cannot be.</param>
    /// <param name="back">Puts one that was back where the chart has it.</param>
    /// <param name="mixed">Whether single labels among them have a number format of their own.</param>
    internal static void DescribeLabel<T>(VbaTypeBuilder<T> t, Func<T, DataLabels> read, Action<T, Func<DataLabels, DataLabels>> change, Func<T, string> linked, Func<T, ChartKind> sort, Func<T, bool>? moved = null, Action<T>? back = null, Func<T, bool>? mixed = null) where T : VbaObject
    {
        // What Excel gives for the number format where not all labels have the same (measured).
        const string Several = ";;;";
        Shows("ShowValue", l => l.Value, (l, on) => l with { Value = on });
        Shows("ShowCategoryName", l => l.Category, (l, on) => l with { Category = on });
        Shows("ShowSeriesName", l => l.Series, (l, on) => l with { Series = on });
        t.Property("ShowPercentage As Boolean", o => read(o).Percent, (o, value) => { var on = value.ToBoolean() && !HasShares(sort(o)) ? throw DrawingErrors.Bad() : value.ToBoolean(); change(o, l => l with { Percent = on }); });
        Shows("ShowBubbleSize", l => l.BubbleSize, (l, on) => l with { BubbleSize = on });
        Shows("ShowLegendKey", l => l.LegendKey, (l, on) => l with { LegendKey = on });
        t.Property("Separator", o => read(o).Separator is { } text ? text : 1, (o, value) => { var between = value.IsText ? value.ToText() : null; change(o, l => l with { Separator = between }); });
        t.Property("Position As XlDataLabelPosition", o => moved?.Invoke(o) == true ? 7 : read(o).Position == DataLabelPosition.Automatic ? LabelPlacesOf(sort(o)).Usual : ChartChoices.LabelPlaces.Of(read(o).Position), (o, value) =>
        {
            var place = LabelPlacesOf(sort(o)).Others.Contains(value.ToInt32()) ? ChartChoices.LabelPlaces.Get(value, "Position", o.Type.Name) : throw DrawingErrors.Failed();
            change(o, l => l with { Position = place });
            back?.Invoke(o);
        });
        t.Property("NumberFormat As String", o => mixed?.Invoke(o) == true ? Several : ChartReferences.FormatTold(read(o).NumberFormat ?? linked(o), ((SheetPart)(object)o).Book), (o, value) => { var format = ChartReferences.FormatGiven(value, ((SheetPart)(object)o).Book, o.Type.Name); change(o, l => l with { NumberFormat = format }); });
        t.Property("NumberFormatLocal", o => mixed?.Invoke(o) == true ? Several : NumberFormat.ToLocal(read(o).NumberFormat ?? linked(o), ((SheetPart)(object)o).Book.Culture), (o, value) =>
        {
            var format = NumberFormat.FromLocal(value.ToText(), ((SheetPart)(object)o).Book.Culture) ?? throw ExcelErrors.CannotSet("NumberFormatLocal", o.Type.Name);
            change(o, l => l with { NumberFormat = format });
        });
        t.Property("NumberFormatLinked As Boolean", o => read(o).NumberFormat == null, (o, value) => { var from = value.ToBoolean() ? null : linked(o); change(o, l => l with { NumberFormat = from == null ? null : l.NumberFormat ?? from }); });
        t.Property("Type", o => read(o) is var l ? (l.Value, l.Category, l.Percent, l.BubbleSize, l.Series, l.LegendKey) switch
        {
            (true, false, false, false, false, false) => 2, (false, true, false, false, false, false) => 4, (false, false, true, false, false, false) => 3, (false, true, true, false, false, false) => 5,
            (false, false, false, true, false, false) => 6, _ => 0,
        } : 0, (o, value) =>
        {
            var type = value.ToInt32();
            change(o, l => l with { Value = type is 2 or 1, Percent = type is 3 or 5, Category = type is 4 or 5, BubbleSize = type == 6 });
        });

        void Shows(string name, Func<DataLabels, bool> get, Func<DataLabels, bool, DataLabels> set) => t.Property(name + " As Boolean", o => get(read(o)), (o, value) => { var on = value.ToBoolean(); change(o, l => set(l, on)); });
    }
}

/// <summary>DataLabels: the labels at the points of a series.</summary>
sealed class DataLabelsObject(SeriesObject series) : ChartPiece(series.Holder)
{
    internal override (int Element, int First, int Second)? Picked => (0, series.Series.Index + 1, 0);

    public static readonly VbaType Described = VbaType.Of<DataLabelsObject>("DataLabels", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        SeriesObject.DescribeLabel(t, o => o.Labels, (o, change) =>
        {
            foreach (var point in o.Own.ToList())
                point.Label = change(point.Label!);
            o.Series.Labels = change(o.Labels);
        }, o => SeriesValues.FormatOf(o.Sheet, o.Series, SeriesPart.Values), o => o.Series.Kind, mixed: o => o.Own.Any(p => p.Label?.NumberFormat != o.Labels.NumberFormat));
        t.Collection<DataLabelsObject>("DataLabel", o => o.Count, (o, index) => o.Find(index));
        t.Property("AutoText As Boolean", _ => true, (_, _) => { });
        t.Property("Orientation", o => o.Series.LabelText.Stacked ? -4166 : o.Series.LabelText.Rotation switch { null or 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) =>
        {
            foreach (var letters in o.Own.Select(p => p.LabelText).Prepend(o.Series.LabelText).ToList())
                ChartReferences.Turn(letters, value);
        });
        t.Property("ShowRange As Boolean", o => o.Series.LabelCells != null, (o, value) =>
        {
            if (!value.ToBoolean())
                o.Series.LabelCells = null;
            else if (o.Series.LabelCells == null)
                throw ExcelErrors.NotDone("ShowRange before the cells of the labels are said (Format.TextFrame2.TextRange.InsertChartField)");
        });
        t.Method("Propagate(Index)", (o, a) =>
        {
            // Nothing happens for 0 (measured).
            if (a[0].ToInt32() is var number && (number < 0 || number > o.Count))
                throw DrawingErrors.Bad();
            if (number > 0)
                o.Series.SpreadLabel(number - 1, o.Count);
        });
        ChartReferences.Aligned(t, o => o.Series.LabelText);
        t.Inherits(Shared);
    });

    ChartSeries Series => series.Series;

    DataLabels Labels => Series.Labels ?? throw ExcelErrors.CannotGet("DataLabels", "Series");

    public override VbaObject? Parent => series;

    protected override string Named => $"Text S{(Series.Index + 1).ToString(CultureInfo.InvariantCulture)}";

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    protected override IReadOnlyList<ShapeLook> Fills => [Series.LabelLook];

    protected override IReadOnlyList<DrawingText> Texts => [Series.LabelText.TextIn(Book, 10)];

    internal override IReadOnlyList<LabelForm> Forms => [new LabelForm(Series, -1), .. Own.Select(p => new LabelForm(Series, p.Index))];

    protected override void Remove() => Series.Labels = null;

    int Count => SeriesValues.Of(Sheet, Series, SeriesPart.Values).Count;

    /// <summary>The points whose labels say something of their own.</summary>
    IEnumerable<ChartPoint> Own => Enumerable.Range(0, Count).Select(Series.Point).Where(p => p.HasOwnLabel);

    protected override IReadOnlyList<ShapeLook> Single => [.. Own.Select(p => p.LabelLook)];

    protected override IReadOnlyList<DrawingText> SingleTexts => [.. Own.Select(p => p.LabelText.TextIn(Book, 10))];

    bool IsThere => Series.Labels != null || Enumerable.Range(0, Count).Any(i => Series.Point(i).Label != null);

    VbaValue Find(VbaValue index) => index.ToInt32() is var place && !IsThere ? throw DrawingErrors.Failed() : place == 0 ? this : place > 0 && place <= Count ? new PointLabelObject(series, place - 1) : throw DrawingErrors.Bad();

    /// <summary>What a series gives for "DataLabels" and "DataLabels(1)": labels it has not are an error only when something is asked of them.</summary>
    public static VbaValue Of(SeriesObject series, VbaArguments a) => new DataLabelsObject(series) is var all && a.Has(0) ? all.Find(a[0]) : all.IsThere ? all : throw DrawingErrors.Failed();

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
        SeriesObject.DescribeLabel(t, o => o.Shown, (o, change) => o.Shown = change(o.Shown), o => o.Linked, o => o.Sort, o => o.IsMoved, o => o.PutBack());
        DescribeWords(t);
        t.Property("AutoText As Boolean", o => o.IsAutomatic, (o, value) => o.IsAutomatic = value.ToBoolean());
        t.Property("ShowRange As Boolean", o => o.ShowsRange, (o, value) => o.ShowsRange = value.ToBoolean());
        t.Property("Width As Double", o => o.Extent.Width, (o, value) => o.Resize(value.ToDouble(), null));
        t.Property("Height As Double", o => o.Extent.Height, (o, value) => o.Resize(null, value.ToDouble()));
        t.Get("_Width As Double", o => o.Extent.Width);
        t.Get("_Height As Double", o => o.Extent.Height);
        t.Inherits(Shared);
    });

    /// <summary>The parts it shows, its number format, its place at the point.</summary>
    protected abstract DataLabels Shown { get; set; }

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    /// <summary>The number format it has from the cells.</summary>
    protected abstract string Linked { get; }

    /// <summary>The kind of the series it is of.</summary>
    protected virtual ChartKind Sort => ChartKind.Other;

    /// <summary>Whether it shows its parts, no text of its own.</summary>
    protected abstract bool IsAutomatic { get; set; }

    /// <summary>Whether it shows the text of a cell of its own.</summary>
    protected abstract bool ShowsRange { get; set; }

    /// <summary>Whether it was moved by hand.</summary>
    protected virtual bool IsMoved => false;

    /// <summary>Puts it back where the chart has it.</summary>
    protected virtual void PutBack()
    {
    }

    /// <summary>Gives it a width or a height, in points.</summary>
    protected virtual void Resize(double? width, double? height) => throw ExcelErrors.NotDone("the size of the label of a trend line");

    public override VbaType Type => Described;
}

/// <summary>The label at a point.</summary>
sealed class PointLabelObject(SeriesObject series, int index) : DataLabelObject(series.Holder)
{
    internal override (int Element, int First, int Second)? Picked => (0, series.Series.Index + 1, index + 1);

    /// <summary>DataLabels(1) is given where the first point has no label, too: what is asked of it is the error (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (Point.Label == null)
            throw DrawingErrors.Failed();
    }

    protected override DataLabels Shown { get => Point.Label ?? series.Series.Labels ?? new DataLabels(); set => Point.Label = value; }

    protected override string Linked => SeriesValues.FormatOf(Sheet, series.Series, SeriesPart.Values);

    protected override ChartKind Sort => series.Series.Kind;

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

    /// <summary>Where the chart draws it, and how large.</summary>
    (double X, double Y, double W, double H)? Drawn => Laid(ChartPartKind.DataLabel, null, series.Series, index)?.Told is { } box ? (box.Left, box.Top, box.Right - box.Left, box.Bottom - box.Top) : null;

    protected override (double Left, double Top) Usual => Drawn is { } at ? (at.X - Inset, at.Y - Inset) : (0, 0);

    protected override (double Width, double Height) Extent => Drawn is { } at ? (at.W, at.H) : base.Extent;

    protected override bool IsMoved => Point.LabelOffset != null;

    protected override void PutBack() => Point.LabelOffset = null;

    /// <summary>A label is told how far it is from where the chart has it. It stays in the chart (measured).</summary>
    protected override ChartPlace? Place
    {
        get => null;
        set
        {
            Own("the place of a label").LabelOffset = value == null ? null : (0, 0);
            if (value is { } place && Drawn is { } at)
                Point.LabelOffset = (Math.Min(place.Left, Math.Max(0, 1 - at.W / Wide)) - at.X / Wide, Math.Min(place.Top, Math.Max(0, 1 - at.H / High)) - at.Y / High);
        }
    }

    /// <summary>What is not said of it stays as it is. The place it has is moved by half of what it grows (measured).</summary>
    protected override void Resize(double? width, double? height)
    {
        var before = Extent;
        if (width is <= 0 || height is <= 0)
            throw ExcelErrors.CannotSet(width != null ? "Width" : "Height", "DataLabel");
        var (wide, high) = (width ?? before.Width, height ?? before.Height);
        var (right, down) = Point.LabelOffset ?? (0, 0);
        Own("the size of a label").LabelSize = (Part(wide, Wide), Part(high, High));
        Point.LabelOffset = (right + (wide - before.Width) / 2 / Wide, down + (high - before.Height) / 2 / High);
    }

    ChartPoint Point => series.Series.Point(index);

    /// <summary>What a label does not say of its look it has from those of all points.</summary>
    protected override FormatPlace? Beneath => series.Series.LabelLook.PlaceIn(Book);

    protected override XElement? UsualFill => new FillFormat(Beneath!).Said;

    protected override XElement? UsualLine => new LineFormat(Beneath!).Said;

    internal override IReadOnlyList<LabelForm> Forms => [new LabelForm(series.Series, index)];

    /// <summary>
    /// The point, for what labels of the newer kinds have not: a text, a place and a size of their own. Their files have no room
    /// for them, and Excel says so of all seven kinds asked (measured).
    /// </summary>
    ChartPoint Own(string what) => Chart.Extended ? throw ExcelErrors.NotDone(what) : Point;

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
                var share = whole > 0 && index < all.Count ? Math.Abs(all[index] ?? 0) / whole : 0;
                // A format given to the labels is that of the shares as well (measured: "00" for 22%).
                parts.Add(NumberFormat.Parse(labels.NumberFormat ?? "0%").Format(CellValue.From(share), Book.Culture).Text);
            }
            return string.Join(labels.Separator ?? Book.Culture.ListSeparator + " ", parts);

            string Formatted(VbaValue value, SeriesPart part) => value.IsEmpty ? "" : value.IsText ? value.ToText()
                : NumberFormat.Parse(labels.NumberFormat ?? SeriesValues.FormatOf(Sheet, series.Series, part)).Format(value.ToDouble(), Book.Culture).Text;
        }
        set => Own("the text of a label").Caption = value;
    }

    protected override string? Formula { get => Point.CaptionFormula; set => Own("the text of a label").CaptionFormula = value; }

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
            if (ChartGroupObject.TypeOf(o.Series.Kind) is not (1 or 2 or 3 or 4 or -4169))
                throw DrawingErrors.Failed();
            var kind = ChartChoices.Trends.TryGet(a.Whole(0, -4132), out var given) ? given : throw ExcelErrors.MethodFailed("Add", "Trendlines");
            // An average runs over fewer values than there are (measured).
            if (kind == TrendlineKind.MovingAverage && a.Whole(2, 2) >= Math.Max(3, SeriesValues.Of(o.Sheet, o.Series, SeriesPart.Values).Count))
                throw ExcelErrors.MethodFailed("Add", "Trendlines");
            o.Series.AddTrendline(new Trendline(kind, kind == TrendlineKind.MovingAverage ? a.Whole(2, 2) : a.Whole(1, 2))
            {
                // The older arguments take whole periods, and round halves to even ones (measured: 0.5 is none).
                Forward = Math.Round(a.Number(3, 0)), Backward = Math.Round(a.Number(4, 0)), Intercept = a.Has(5) ? a.Number(5, 0) : null, ShowEquation = a.Flag(6, false), ShowRSquared = a.Flag(7, false), Name = a.Text(8),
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
    internal override (int Element, int First, int Second)? Picked => (8, series.Series.Index + 1, index + 1);

    public static readonly VbaType Described = VbaType.Of<TrendlineObject>("Trendline", t =>
    {
        DescribePiece(t, Has.Border | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Get("Index As Long", o => o.Place + 1);
        t.Property("Name As String", o => o.Shown, (o, value) => o.Line = o.Line with { Name = value.ToText() });
        t.Property("NameIsAuto As Boolean", o => o.Line.Name == null, (o, value) => o.Line = o.Line with { Name = value.ToBoolean() ? null : o.Shown });
        t.Property("Type As XlTrendlineType", o => ChartChoices.Trends.Of(o.Line.Kind), (o, value) => o.Line = o.Line with { Kind = ChartChoices.Trends.Get(value, "Type", "Trendline") });
        t.Property("Order As Long", o => o.Line.Kind == TrendlineKind.Polynomial ? o.Line.Order : 2, (o, value) => o.Line = o.Line with { Kind = TrendlineKind.Polynomial, Order = value.ToInt32() });
        t.Property("Period As Long", o => o.Line.Kind == TrendlineKind.MovingAverage ? o.Line.Order : 2, (o, value) => o.Line = o.Line with { Kind = TrendlineKind.MovingAverage, Order = value.ToInt32() });
        t.Property("Forward2 As Double", o => o.Line.Forward, (o, value) => o.Line = o.Line with { Forward = value.ToDouble() });
        t.Property("Backward2 As Double", o => o.Line.Backward, (o, value) => o.Line = o.Line with { Backward = value.ToDouble() });
        t.Property("Forward As Long", o => Math.Round(o.Line.Forward), (o, value) => o.Line = o.Line with { Forward = value.ToInt32() });
        t.Property("Backward As Long", o => Math.Round(o.Line.Backward), (o, value) => o.Line = o.Line with { Backward = value.ToInt32() });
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
            return Line.Name ?? NameOf(Book, Line, series.Call("Name").ToText());
        }
    }

    /// <summary>The name Excel gives a trend line that has none.</summary>
    internal static string NameOf(Workbook book, Trendline line, string series)
    {
        var kind = line.Kind switch { TrendlineKind.Exponential => "exp", TrendlineKind.Logarithmic => "log", TrendlineKind.Polynomial => "poly", TrendlineKind.Power => "power", TrendlineKind.MovingAverage => "movingAvg", _ => "linear" };
        return Pptx.Charts.ChartRenderer.TrendName(kind, line.Order, series, book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase));
    }

    public override object Identity => (series.Identity, index, nameof(TrendlineObject));

    public override VbaObject? Parent => series;

    protected override string Named => Shown;

    protected override IReadOnlyList<ShapeLook> Fills => [Series.TrendlineLook(index)];

    protected override AutomaticLook Automatic => new(null, 0);

    protected override void Remove() => Series.DeleteTrendline(index);

    public override VbaType Type => Described;
}

/// <summary>The label of a trend line: its equation and how well it fits, or words of its own.</summary>
sealed class TrendLabelObject(TrendlineObject line) : DataLabelObject(line.Holder)
{
    internal override (int Element, int First, int Second)? Picked => line.Picked;

    public override VbaObject? Parent => line;

    protected override string Named => $"Text S{(line.Series.Index + 1).ToString(CultureInfo.InvariantCulture)}T{(line.Index + 1).ToString(CultureInfo.InvariantCulture)}";

    /// <summary>What labels of points show of their point, this one does not know (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (member.Name is "Position" or "Separator" or "ShowBubbleSize" or "ShowCategoryName" or "ShowPercentage" or "ShowRange" or "ShowSeriesName" or "ShowValue")
            throw DrawingErrors.Failed();
    }

    protected override string Text
    {
        get => line.Series.TrendlineWords(line.Index) ?? line.Series.TrendlineSays(line.Index, [.. Points()]) ?? "";
        set => line.Series.SetTrendlineWords(line.Index, value);
    }

    /// <summary>What the line is fitted to: the values, and where they stand.</summary>
    IEnumerable<(double X, double Y)> Points()
    {
        var values = SeriesValues.Numbers(Sheet, line.Series, SeriesPart.Values);
        var along = ChartGroupObject.TypeOf(line.Series.Kind) == -4169 ? SeriesValues.Numbers(Sheet, line.Series, SeriesPart.Categories) : [];
        for (var i = 0; i < values.Count; i++)
        {
            if (values[i] is { } y && (i < along.Count ? along[i] : i + 1) is { } x)
                yield return (x, y);
        }
    }

    protected override string? Formula { get => null; set => throw NotKnown(); }

    protected override ChartPart? Drawn => Laid(ChartPartKind.TrendlineLabel, null, line.Series, line.Index);

    protected override ChartText Letters => line.Series.TrendlineText(line.Index);

    // Its text is not known, so it is not written out when single letters change.
    protected override IReadOnlyList<DrawingText> Texts => [Letters.TextIn(Book, Size)];

    protected override IReadOnlyList<ShapeLook> Fills => [line.Series.TrendlineTextLook(line.Index)];

    protected override DataLabels Shown
    {
        get => new() { Value = false, Category = true, NumberFormat = line.Series.TrendlineFormat(line.Index) ?? "General" };
        set => line.Series.SetTrendlineFormat(line.Index, value == Shown with { NumberFormat = value.NumberFormat } ? value.NumberFormat : throw NotKnown());
    }

    protected override string Linked => "General";

    protected override bool IsAutomatic
    {
        get => line.Series.TrendlineWords(line.Index) == null;
        set
        {
            if (value != IsAutomatic)
                line.Series.SetTrendlineWords(line.Index, value ? null : Text);
        }
    }

    protected override bool ShowsRange { get => false; set => throw NotKnown(); }

    protected override void Remove()
    {
        line.Let("DisplayEquation", false);
        line.Let("DisplayRSquared", false);
    }

    static VbaException NotKnown() => ExcelErrors.NotForIt();
}

/// <summary>ErrorBars: how far the values of a series may be off.</summary>
sealed class ErrorBarsObject(SeriesObject series) : ChartPiece(series.Holder)
{
    internal override (int Element, int First, int Second)? Picked => (series.Series.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D ? 11 : 9, series.Series.Index + 1, 0);

    public static readonly VbaType Described = VbaType.Of<ErrorBarsObject>("ErrorBars", t =>
    {
        DescribePiece(t, Has.Name | Has.Border | Has.ClearFormats | Has.Delete | Has.Properties);
        t.Property("EndStyle As XlEndStyleCap", o => (o.Owner.Upright ?? o.Owner.Across ?? throw ExcelErrors.Failed()).Cap ? 1 : 2, (o, value) =>
        {
            var cap = value.ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.CannotSet("EndStyle", "ErrorBars") };
            if (o.Owner.Upright is { } upright)
                o.Owner.Upright = upright with { Cap = cap };
            if (o.Owner.Across is { } across)
                o.Owner.Across = across with { Cap = cap };
        });
        t.Inherits(Shared);
    });

    ChartSeries Series => series.Series;

    SeriesObject Owner => series;

    public override VbaObject? Parent => series;

    protected override string Named => "Error Bars";

    protected override AutomaticLook Automatic => new(null, 0);

    /// <summary>The look of bars the file has no place for: that of a pie's.</summary>
    readonly XElement aside = new(ChartXml.C + "errBars");

    protected override IReadOnlyList<ShapeLook> Fills => new[] { Series.ErrorBars != null ? Series.ErrorBarLook : null, Series.HorizontalErrorBars != null ? Series.HorizontalErrorBarLook : null }.OfType<ShapeLook>().ToList() is { Count: > 0 } looks
        ? looks : [new ShapeLook(() => aside, "spPr", change => change(), 9525, ["spPr"])];

    protected override void Remove()
    {
        series.Upright = null;
        series.Across = null;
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
            series.Across = bars;
        else
            series.Upright = bars;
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
