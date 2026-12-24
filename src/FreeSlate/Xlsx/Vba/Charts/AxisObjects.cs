using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Which axis of a chart is meant: XlAxisType and XlAxisGroup.</summary>
enum AxisSort
{
    Category = 1,
    Value = 2,
    Series = 3,
}

/// <summary>Axes: the axes of a chart.</summary>
sealed class AxesObject(ChartObject chart) : SheetPart(chart.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<AxesObject>("Axes", t =>
    {
        t.Get("Count As Long", o => o.All.Count());
        t.Method("Item(Type As XlAxisType, [AxisGroup As XlAxisGroup = 1]) As Axis", (o, a) => Find(o.Holder, a[0].ToInt32(), a.Whole(1, 1)));
        t.Method("_Default(Type As XlAxisType, [AxisGroup As XlAxisGroup = 1]) As Axis", (o, a) => Find(o.Holder, a[0].ToInt32(), a.Whole(1, 1)));
        t.Default("_Default");
        t.Each(o => o.All.Select(axis => (VbaValue)axis));
        t.Inherits(Shared);
    });

    ChartObject Holder => chart;

    IEnumerable<AxisObject> All => new[] { (1, 1), (2, 1), (1, 2), (2, 2), (3, 1) }.Where(p => Has(chart.Chart, (AxisSort)p.Item1, p.Item2 == 2)).Select(p => new AxisObject(chart, (AxisSort)p.Item1, p.Item2 == 2));

    /// <summary>An axis of the engine; null where the chart has none of the kind.</summary>
    public static ChartAxis? Of(Chart chart, AxisSort sort, bool second) => sort switch
    {
        AxisSort.Category => second ? chart.SecondCategoryAxis : chart.CategoryAxis,
        AxisSort.Value => second ? chart.SecondValueAxis : chart.ValueAxis,
        _ => second ? null : chart.SeriesAxis,
    };

    /// <summary>Whether macros see the axis: the names around a net are none (measured).</summary>
    public static bool Has(Chart chart, AxisSort sort, bool second) => Of(chart, sort, second) is { Visible: true } && !(sort == AxisSort.Category && chart.Groups.Any(g => g.OnSecondAxis == second && g.Kind is >= ChartKind.Radar and <= ChartKind.RadarFilled));

    /// <summary>What a chart gives for "Axes(xlValue)": an axis that is not shown raises an error (measured).</summary>
    public static AxisObject Find(ChartObject chart, int type, int group) => type is >= 1 and <= 3 && group is 1 or 2 && Has(chart.Chart, (AxisSort)type, group == 2)
        ? new AxisObject(chart, (AxisSort)type, group == 2) : throw (chart.Chart.CategoryAxis == null && chart.Chart.ValueAxis == null ? new VbaException(-2147467261) : DrawingErrors.Failed());

    public override VbaObject? Parent => chart;

    public override VbaType Type => Described;
}

/// <summary>Axis: an axis of a chart.</summary>
sealed class AxisObject(ChartObject chart, AxisSort sort, bool second) : ChartPiece(chart)
{
    public static readonly VbaType Described = VbaType.Of<AxisObject>("Axis", t =>
    {
        DescribePiece(t, Has.Border | Has.Delete | Has.Properties);
        t.Get("Type As XlAxisType", o => (int)o.Sort);
        t.Harmless("Type");
        t.Get("AxisGroup As XlAxisGroup", o => o.IsSecond ? 2 : 1);

        // The scale. What is not said is what the chart finds fit for its values.
        Scaled("MinimumScale", a => a.Minimum, (a, v) => a.Minimum = v, s => s.Min);
        Scaled("MaximumScale", a => a.Maximum, (a, v) => a.Maximum = v, s => s.Max);
        Scaled("MajorUnit", a => a.MajorUnit, (a, v) => a.MajorUnit = v, s => s.MajorUnit);
        Scaled("MinorUnit", a => a.MinorUnit, (a, v) => a.MinorUnit = v, s => s.MinorUnit);
        t.Property("ScaleType As XlScaleType", o => o.Valued("ScaleType").LogBase == null ? -4132 : -4133, (o, value) => o.Valued("ScaleType").LogBase = value.ToInt32() switch { -4132 => null, -4133 => o.Axis.LogBase ?? 10, _ => throw ExcelErrors.CannotSet("ScaleType", "Axis") });
        t.Property("LogBase As Double", o => o.IsDated ? throw ExcelErrors.CannotGet("LogBase", "Axis") : o.Valued("LogBase").LogBase ?? throw ExcelErrors.CannotGet("LogBase", "Axis"), (o, value) => o.Valued("LogBase").LogBase = value.ToDouble());
        t.Property("ReversePlotOrder As Boolean", o => o.Axis.Reversed, (o, value) => o.Axis.Reversed = value.ToBoolean());

        // Where the other axis crosses it. The engine says it of the axis that is crossed.
        t.Property("Crosses As XlAxisCrosses", o => o.Sort == AxisSort.Series ? throw ExcelErrors.NotForIt() : o.Axis.CrossesAtMaximum ? 2 : o.Axis.CrossesAtMinimum ? 4 : o.Axis.CrossesAt == null ? -4105 : -4114, (o, value) =>
        {
            switch (value.ToInt32())
            {
                case -4105:
                    o.Axis.CrossesAt = null;
                    o.Axis.CrossesAtMaximum = false;
                    break;
                case 2:
                    o.Axis.CrossesAtMaximum = true;
                    break;
                case 4:
                    o.Axis.CrossesAtMinimum = true;
                    break;
                case -4114:
                    o.Axis.CrossesAt ??= o.Sort == AxisSort.Category ? 1 : 0;
                    break;
                default:
                    throw ExcelErrors.CannotSet("Crosses", "Axis");
            }
        });
        t.Property("CrossesAt As Double", o => o.Sort == AxisSort.Series ? throw ExcelErrors.NotForIt() : o.Axis.CrossesAt ?? (o.Axis.CrossesAtMaximum ? o.Scale().Max : o.Sort == AxisSort.Category ? 0 : o.Axis.CrossesAtMinimum ? o.Scale().Min : o.Axis.LogBase != null ? Math.Clamp(1, o.Scale().Min, o.Scale().Max) : Math.Max(0, o.Scale().Min)), (o, value) => o.Axis.CrossesAt = value.ToDouble());
        t.Property("AxisBetweenCategories As Boolean", o => o.Categorical("AxisBetweenCategories", false).BetweenMarks, (o, value) => o.Categorical("AxisBetweenCategories").BetweenMarks = value.ToBoolean());

        // Marks and labels.
        t.Property("MajorTickMark As XlTickMark", o => ChartChoices.Ticks.Of(o.Axis.MajorTicks), (o, value) => o.Axis.MajorTicks = Known(ChartChoices.Ticks, value));
        t.Property("MinorTickMark As XlTickMark", o => ChartChoices.Ticks.Of(o.Axis.MinorTicks), (o, value) => o.Axis.MinorTicks = Known(ChartChoices.Ticks, value));
        t.Property("TickLabelPosition As XlTickLabelPosition", o => ChartChoices.TickPlaces.Of(o.Axis.Labels), (o, value) => o.Axis.Labels = Known(ChartChoices.TickPlaces, value));
        t.Get("TickLabels As TickLabels", o => new TickLabelsObject(o));
        t.Property("TickLabelSpacing As Long", o => o.Spacing.LabelEvery ?? (o.Axis.ShowsDates ? (int)o.Scale().MajorUnit : 1), (o, value) => o.Categorical("TickLabelSpacing").LabelEvery = Spaced(value));
        t.Property("TickLabelSpacingIsAuto As Boolean", o => o.Spacing.LabelEvery == null, (o, value) => o.Categorical("TickLabelSpacingIsAuto").LabelEvery = value.ToBoolean() ? null : o.Axis.LabelEvery ?? 1);
        t.Property("TickMarkSpacing As Long", o => o.Spacing.MarkEvery ?? (o.IsNumbers ? 0 : 1), (o, value) => o.Categorical("TickMarkSpacing").MarkEvery = Spaced(value));

        // Its title and its lines.
        t.Property("HasTitle As Boolean", o => o.Axis.HasTitle, (o, value) =>
        {
            if (value.ToBoolean())
                o.Axis.MakeTitle();
            else
                o.Axis.Title = null;
        });
        t.Get("AxisTitle As AxisTitle", o => o.Axis.HasTitle ? new AxisTitleObject(o) : throw ExcelErrors.Deleted());
        t.Property("HasMajorGridlines As Boolean", o => o.Axis.GridLines, (o, value) => o.Axis.GridLines = value.ToBoolean());
        t.Property("HasMinorGridlines As Boolean", o => o.Axis.MinorGridLines, (o, value) => o.Axis.MinorGridLines = value.ToBoolean());
        t.Get("MajorGridlines As Gridlines", o => o.Axis.GridLines ? new ChartLineObject(o, "Gridlines", _ => o.Axis.GridLineLook, _ => o.Axis.GridLines = false) : throw DrawingErrors.Failed());
        t.Get("MinorGridlines As Gridlines", o => o.Axis.MinorGridLines ? new ChartLineObject(o, "Gridlines", _ => o.Axis.MinorGridLineLook, _ => o.Axis.MinorGridLines = false, 50000) : throw DrawingErrors.Failed());

        // The categories.
        t.Property("CategoryNames", o => o.Sort == AxisSort.Series ? ChartReferences.Array([.. o.Chart.Series.Select(s => (VbaValue)new SeriesObject(o.Holder, s).Call("Name"))]) : o.Categorical("CategoryNames") is { } ? ChartReferences.Array(o.Names()) : VbaValue.Null, (o, value) =>
        {
            foreach (var series in o.Chart.Series.Where(s => s.OnSecondAxis == o.IsSecond).ToList())
                new SeriesObject(o.Holder, series).Let("XValues", value);
        });
        t.TakesObjects("CategoryNames");
        t.Property("CategoryType As XlCategoryType", o => ChartChoices.Categories.Of(o.Categorical("CategoryType", false).Kind), (o, value) => o.Categorical("CategoryType").Kind = ChartChoices.Categories.Get(value, "CategoryType", "Axis"));
        t.Property("BaseUnit As XlTimeUnit", o => ChartChoices.Times.Of(o.Categorical("BaseUnit", false) is var axis && o.IsDated ? o.Calendar().Unit : axis.BaseUnit ?? AxisTimeUnit.Days), (o, value) => o.Categorical("BaseUnit").BaseUnit = ChartChoices.Times.Get(value, "BaseUnit", "Axis"));
        t.Property("BaseUnitIsAuto As Boolean", o => o.Categorical("BaseUnitIsAuto", false).BaseUnit == null, (o, value) => o.Categorical("BaseUnitIsAuto").BaseUnit = value.ToBoolean() ? null : o.IsDated ? o.Calendar().Unit : o.Axis.BaseUnit ?? AxisTimeUnit.Days);
        t.Property("MajorUnitScale As XlTimeUnit", o => o.Axis.ShowsDates ? ChartChoices.Times.Of(o.Categorical("MajorUnitScale", false).SaidTimeUnit(true) ?? o.Calendar().Step) : throw ExcelErrors.NotForIt(), (o, value) => o.Categorical("MajorUnitScale").MajorTimeUnit = ChartChoices.Times.Get(value, "MajorUnitScale", "Axis"));
        t.Property("MinorUnitScale As XlTimeUnit", o => ChartChoices.Times.Of(o.Categorical("MinorUnitScale", false).SaidTimeUnit(false) ?? (o.Axis.ShowsDates ? o.Calendar().Unit : AxisTimeUnit.Days)), (o, value) => o.Categorical("MinorUnitScale").MinorTimeUnit = ChartChoices.Times.Get(value, "MinorUnitScale", "Axis"));
        t.Refused("CategorySortOrder", "is not done here");

        // The unit its numbers are told in.
        t.Property("DisplayUnit As XlDisplayUnit", o => o.Unified("DisplayUnit").DisplayUnit is not { } unit ? -4142 : Array.IndexOf(ChartChoices.Units, unit) is >= 0 and var place ? place == 8 ? -10 : -2 - place : -4114, (o, value) =>
        {
            var number = value.ToInt32();
            o.Valued("DisplayUnit").DisplayUnit = number switch
            {
                -4142 => null,
                -4114 => o.Axis.DisplayUnit ?? 1,
                -10 => 1e12,
                <= -2 and >= -9 => ChartChoices.Units[-2 - number],
                _ => throw ExcelErrors.CannotSet("DisplayUnit", "Axis"),
            };
        });
        t.Property("DisplayUnitCustom As Double", o => o.Unified("DisplayUnitCustom").DisplayUnit ?? 1, (o, value) => o.Valued("DisplayUnitCustom").DisplayUnit = value.ToDouble());
        t.Property("HasDisplayUnitLabel As Boolean", o => o.Unified("HasDisplayUnitLabel").DisplayUnitLabel, (o, value) => o.Valued("HasDisplayUnitLabel").DisplayUnitLabel = value.ToBoolean());
        t.Get("DisplayUnitLabel As DisplayUnitLabel", o => o.Axis.DisplayUnitLabel ? new DisplayUnitObject(o) : throw ExcelErrors.CannotGet("DisplayUnitLabel", "Axis"));

        // Its place, along the plot area.
        foreach (var name in new[] { "Left", "Top", "Width", "Height" })
            t.Get(name + " As Double", o => o.Box(name));
        t.Inherits(Shared);

        void Scaled(string name, Func<ChartAxis, double?> read, Action<ChartAxis, double?> write, Func<Pptx.Charts.AxisScale, double> found)
        {
            t.Property(name + " As Double", o => o.Scalable(name) is var axis && (o.IsNumbers || o.Axis.ShowsDates) ? read(axis) ?? found(o.Scale()) : found(o.Scale()), (o, value) =>
            {
                var number = value.ToDouble();
                if (name.EndsWith("Unit", StringComparison.Ordinal) && !(number > 0))
                    throw DrawingErrors.Failed();
                var axis = o.Scalable(name);
                // Between powers a step is the base at least, and there is no way down to 0 (measured: vbaexcel3/12, Powers).
                if (axis.LogBase is { } root && (name.EndsWith("Unit", StringComparison.Ordinal) ? number < root : number <= 0))
                    throw name.EndsWith("Unit", StringComparison.Ordinal) ? DrawingErrors.Failed() : ExcelErrors.CannotSet(name, "Axis");
                // An end beyond the other one frees that, and units stay in their order (measured).
                if (name == "MaximumScale" && axis.Minimum >= number)
                    axis.Minimum = null;
                if (name == "MinimumScale" && axis.Maximum <= number)
                    axis.Maximum = null;
                if (name == "MajorUnit" && axis.MinorUnit > number)
                    axis.MinorUnit = null;
                if (name == "MinorUnit" && axis.LogBase == null && o.Scale().MajorUnit < number)
                    axis.MajorUnit = number;
                write(axis, number);
            });
            t.Property(name + "IsAuto As Boolean", o => read(o.Scalable(name + "IsAuto")) == null, (o, value) =>
            {
                var axis = o.Scalable(name + "IsAuto");
                write(axis, value.ToBoolean() ? null : read(axis) ?? found(o.Scale()));
            });
        }
    });

    static T Known<T>(Choices<T> choices, VbaValue value) where T : notnull => choices.TryGet(value, out var known) ? known : throw DrawingErrors.Failed();

    static int Spaced(VbaValue value) => value.ToInt32() is >= 1 and <= 31999 and var every ? every : throw DrawingErrors.Failed();

    public AxisSort Sort => sort;

    public bool IsSecond => second;

    public ChartAxis Axis => AxesObject.Of(Chart, sort, second) ?? throw ExcelErrors.Failed();

    /// <summary>Whether the axis runs from left to right: that of the categories, but in bars that of the values.</summary>
    public bool IsAcross => Chart.Groups.Any(g => g.Kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent) == (sort == AxisSort.Value);

    /// <summary>Whether its places are numbers: the values, and both axes of points.</summary>
    bool IsNumbers => sort == AxisSort.Value || sort == AxisSort.Category && Chart.Groups.Any(g => g.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D);

    /// <summary>The axis for a setting only those of numbers have, and, for the ends and the units, those of dates.</summary>
    ChartAxis Scalable(string member) => IsNumbers || sort == AxisSort.Category && (Axis.ShowsDates || IsDated) ? Axis : throw ExcelErrors.NotForIt();

    /// <summary>Whether what names the points is dates, however the axis takes them.</summary>
    bool IsDated => sort == AxisSort.Category && !IsNumbers && Leading.Categories is { } cells && ChartCells.Of(Sheet, cells) is { } named && named.Read(false).AreDates;

    /// <summary>
    /// What an axis of dates begins and ends with, the unit it counts, and how far its labels lie apart and in what (measured: vbaexcel3/12, Dates and Spans).
    /// </summary>
    (Pptx.Charts.AxisScale Scale, AxisTimeUnit Unit, AxisTimeUnit Step) Calendar()
    {
        var (axis, system) = (Axis, Book.Date1904 ? 1462 : 0);
        var days = SeriesValues.Numbers(Sheet, Leading, SeriesPart.Categories).OfType<double>().Where(d => d is >= 0 and < 2958466).Select(Math.Floor).Order().ToList();
        if (days.Count == 0)
            days.Add(1);
        var unit = axis.BaseUnit ?? ChartCaches.UnitOf(days);
        var (from, to) = (Date(days[0]), Date(days[^1]));
        var count = 1 + unit switch { AxisTimeUnit.Days => days[^1] - days[0], AxisTimeUnit.Months => (to.Year - from.Year) * 12 + to.Month - from.Month, _ => to.Year - from.Year };
        var room = IsAcross ? new PlotAreaObject(Holder).Call("InsideWidth").ToDouble() : new PlotAreaObject(Holder).Call("InsideHeight").ToDouble();
        var (major, step) = axis.MajorUnit is { } own ? (own, axis.SaidTimeUnit(true) ?? unit) : Fitting(unit, Math.Max(1, room) / count, days[0], days[^1]);
        return (new Pptx.Charts.AxisScale(Start(days[0]), Start(days[^1]), major, axis.MinorUnit ?? 1), unit, step);

        DateTime Date(double day) => DateTime.FromOADate(day + system);

        double Start(double day) => Date(day) is var date && unit switch { AxisTimeUnit.Days => date, AxisTimeUnit.Months => new DateTime(date.Year, date.Month, 1), _ => new DateTime(date.Year, 1, 1) } is var start ? start.ToOADate() - system : day;
    }

    /// <summary>
    /// How far the labels of an axis of dates lie apart where nobody says it: each has a line of letters and a fifth beside it, or its own width where that is less. Days go by one, two, seven and
    /// fourteen, then by months while a year is wide enough for its label, then by years (measured: vbaexcel3/12, Spans, with 576 spans).
    /// </summary>
    /// <param name="unit">The unit the axis counts.</param>
    /// <param name="point">The room of one of them in points.</param>
    (double Major, AxisTimeUnit Step) Fitting(AxisTimeUnit unit, double point, double first, double last)
    {
        var axis = Axis;
        var size = axis.Text.FontSize ?? Chart.Text.FontSize ?? 10;
        var font = Book.TextMeasurer.Font(new TickLabelsObject(this).Call("Font").AsObject!.Call("Name").ToText(), size * 20, false, false);
        double Width(double day) => font.Width(NumberFormat.Parse(OfLabels).Format(CellValue.From(day), Book.Culture, Book.Date1904).Text) * 0.75 / 20;
        var (own, widest) = (Width(first), Math.Max(Width(first), Width(last)));
        var least = 1.2 * Math.Min(own, 1.22 * size);
        if (unit == AxisTimeUnit.Days)
        {
            if (14 * point >= 1.05 * widest - 1)
            {
                foreach (var days in new[] { 1, 2, 7, 14 })
                {
                    if (days * point >= least)
                        return (days, unit);
                }
            }
            if (365 * point >= 2.5 * widest)
                return (Math.Max(1, Math.Ceiling(least / (30.4 * point))), AxisTimeUnit.Months);
            return (Math.Max(1, Math.Ceiling(least / (365 * point))), AxisTimeUnit.Years);
        }
        var steps = Math.Max(1, Math.Ceiling(least / point - 1e-9));
        return unit == AxisTimeUnit.Months && steps > 48 && 12 * point < widest ? (Math.Ceiling(least / (12 * point)), AxisTimeUnit.Years) : (steps, unit);
    }

    /// <summary>The number format of the labels.</summary>
    string OfLabels => Axis.NumberFormat ?? SeriesValues.FormatOf(Sheet, Leading, SeriesPart.Categories);

    /// <summary>The names of the categories; those of dates are as many units from the first on as there are points (measured: seven days apart they are told as days that follow one another).</summary>
    IReadOnlyList<VbaValue> Names()
    {
        var names = SeriesValues.Of(Sheet, Leading, SeriesPart.Categories, true);
        if (!IsDated || !Axis.ShowsDates)
            return [.. names.Select(n => n.IsText || n.IsEmpty ? n : (VbaValue)n.ToText())];
        var ((from, _, _, _, _), unit, _) = Calendar();
        var system = Book.Date1904 ? 1462 : 0;
        var first = DateTime.FromOADate(from + system);
        var format = ChartCells.Of(Sheet, Leading.Categories!)!.Places().First() is var (sheet, row, column) ? sheet.Style(row, column).NumberFormat(Book.Culture) : NumberFormat.General;
        return [.. Enumerable.Range(0, Math.Min(names.Count, 32000)).Select(i => (VbaValue)format.Format(CellValue.From((unit switch { AxisTimeUnit.Days => first.AddDays(i), AxisTimeUnit.Months => first.AddMonths(i), _ => first.AddYears(i) }).ToOADate() - system),
            Book.Culture, Book.Date1904).Text)];
    }

    ChartAxis Valued(string member) => IsNumbers ? Axis : throw ExcelErrors.NotForIt();

    /// <summary>The axis for its unit, which that of shares of a hundred has not.</summary>
    ChartAxis Unified(string member) => IsNumbers && !(sort == AxisSort.Value && Chart.Groups.Any(g => g.OnSecondAxis == second && ChartGroupObject.IsPercent(g.Kind))) ? Axis : throw ExcelErrors.NotForIt();

    /// <summary>The axis for a setting only those of categories have, and, for some, that of the series behind one another.</summary>
    ChartAxis Categorical(string member, bool deep = true) => !IsNumbers && (deep || sort != AxisSort.Series) ? Axis : throw ExcelErrors.NotForIt();

    /// <summary>The axis for how many labels and marks it leaves out: Excel tells that of the x values of points, too.</summary>
    ChartAxis Spacing => sort != AxisSort.Value ? Axis : throw ExcelErrors.NotForIt();

    /// <summary>The series that gives the axis its categories.</summary>
    ChartSeries Leading => Chart.Series.FirstOrDefault(s => s.OnSecondAxis == second) ?? Chart.Series.FirstOrDefault() ?? throw ExcelErrors.Failed();

    /// <summary>
    /// The scale the chart finds for the values, by the rules it is drawn with. How many steps there are depends on the room, which is reckoned here from the height of the chart: where a letter's height
    /// decides between two steps, Excel's may be the other.
    /// </summary>
    public Pptx.Charts.AxisScale Scale()
    {
        var chart = Chart;
        if (sort == AxisSort.Category && !IsNumbers)
            return Axis.ShowsDates ? Calendar().Scale : new Pptx.Charts.AxisScale(1, Math.Max(1, SeriesValues.Of(Sheet, Leading, SeriesPart.Values).Count), 1, 1);
        var groups = chart.Groups.Where(g => g.OnSecondAxis == second).ToList();
        var (least, most) = (double.PositiveInfinity, double.NegativeInfinity);
        void Take(double value) => (least, most) = (Math.Min(least, value), Math.Max(most, value));
        var percent = groups.Count > 0 && groups.All(g => ChartGroupObject.IsPercent(g.Kind));
        foreach (var group in groups)
        {
            var points = group.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D;
            var lines = group.Series.Select(s => SeriesValues.Numbers(chart.Sheet, s, points && sort == AxisSort.Category ? SeriesPart.Categories : SeriesPart.Values)).ToList();
            if (!ChartGroupObject.IsStacked(group.Kind) && !ChartGroupObject.IsPercent(group.Kind))
            {
                foreach (var value in lines.SelectMany(l => l).OfType<double>())
                    Take(value);
                continue;
            }
            for (var i = 0; i < lines.Select(l => l.Count).DefaultIfEmpty(0).Max(); i++)
            {
                var values = lines.Select(l => i < l.Count ? l[i] ?? 0 : 0).ToList();
                var (above, below) = (values.Where(v => v > 0).Sum(), values.Where(v => v < 0).Sum());
                var whole = ChartGroupObject.IsPercent(group.Kind) ? Math.Max(1e-300, above - below) : 1;
                Take(above / whole);
                Take(below / whole);
            }
        }
        if (double.IsInfinity(least))
            (least, most) = (0, 1);
        var axis = Axis;
        var size = axis.Text.FontSize ?? chart.Text.FontSize ?? (chart.IsPlain ? 10 : 9);
        // As it is drawn (ChartRenderer.ScaleValueAxis): what stands above and below is left out, and two lines of letters. A single series has its name as a title until somebody takes that away.
        var title = chart.ShowsTitle ? 29.2 : 0;
        var legend = chart.Legend is LegendPosition.Top or LegendPosition.Bottom ? size * 1.22 + 11 : 0;
        var room = IsAcross ? (Wide - 60) / (3.78 * size) : (High - 22.2 - title - legend) / (size * 1.22) - 2;
        var model = new Pptx.Charts.ChartAxis { Element = axis.Element, Min = axis.Minimum, Max = axis.Maximum, MajorUnit = axis.MajorUnit, MinorUnit = axis.MinorUnit, LogBase = axis.LogBase };
        return Pptx.Charts.AxisScaling.Compute(least, most, model, Math.Clamp((int)Math.Floor(room), 1, 10), percent, powers: Marks((High - 22.2 - title - legend - size * 1.22 - 3.4) * 10 / size, axis.LogBase));
    }

    /// <summary>How many powers of a base below 10 an axis marks, which has so much room for letters of 10 points; those of greater ones it tells all (measured: vbaexcel3/12, Steps).</summary>
    static double Marks(double room, double? root)
    {
        if (root is not < 10)
            return double.MaxValue;
        (double Room, double Marks)[] known = [(33, 1.38), (83, 6.9), (133, 13.9), (233, 25.5), (383, 45)];
        var at = Math.Clamp(Array.FindIndex(known, k => k.Room >= room) is >= 0 and var found ? found : known.Length - 1, 1, known.Length - 1);
        var (from, to) = (known[at - 1], known[at]);
        return Math.Max(1, from.Marks + (to.Marks - from.Marks) * (room - from.Room) / (to.Room - from.Room));
    }

    /// <summary>The words Excel puts beside an axis whose numbers are told in a unit.</summary>
    public static string UnitWords(Workbook book, double unit)
    {
        var german = book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
        return unit switch
        {
            100 => german ? "Hunderte" : "Hundreds",
            1000 => german ? "Tausende" : "Thousands",
            1e6 => german ? "Millionen" : "Millions",
            1e9 => german ? "Milliarden" : "Billions",
            1e12 => german ? "Billionen" : "Trillions",
            _ => "x " + unit.ToString("0", CultureInfo.InvariantCulture),
        };
    }

    /// <summary>Whether it runs from left to right and counts, so that half of its last number stands beyond its end.</summary>
    internal bool CountsAcross => IsAcross && IsNumbers;

    /// <summary>The width of its widest label, that of the last one, and the height of a line of them.</summary>
    internal (double Widest, double Last, double Line) LabelSizes
    {
        get
        {
            var axis = Axis;
            var size = axis.Text.FontSize ?? Chart.Text.FontSize ?? (Chart.IsPlain ? 10 : 9);
            var letters = axis.Text.FamilyIn(Book);
            var format = NumberFormat.Parse(axis.NumberFormat ?? new TickLabelsObject(this).OfCells);
            string Written(VbaValue name) => name.IsText || name.IsEmpty ? name.ToText() : format.Format(CellValue.From(name.ToDouble()), Book.Culture, Book.Date1904).Text;
            // Not the dates the axis counts, whose steps depend on this room.
            var names = !IsNumbers ? [.. SeriesValues.Of(Sheet, Leading, SeriesPart.Categories, true).Take(1000).Select(Written)]
                : Scale() is var scale ? scale.Ticks().Take(1000).Select(v => format.Format(CellValue.From(v / (axis.DisplayUnit ?? 1)), Book.Culture, Book.Date1904).Text).ToList() : [];
            var widths = names.Select(n => WidthOf(n, letters, size)).DefaultIfEmpty(0).ToList();
            return (widths.Max(), widths[^1], LineOf(size));
        }
    }

    /// <summary>The room of the axis with its marks and labels, which begins six points beyond them (measured: vbaexcel3/12, Places).</summary>
    double Box(string side)
    {
        var plot = new PlotAreaObject(Holder);
        double Inside(string name) => plot.Call("Inside" + name).ToDouble();
        return (side, IsAcross) switch
        {
            ("Left", true) => Inside("Left"),
            ("Left", false) => second ? Inside("Left") + Inside("Width") : Inside("Left") - LabelSizes.Widest - Gap,
            ("Top", true) => second ? Inside("Top") - LabelSizes.Line - 8 : Inside("Top") + Inside("Height"),
            ("Top", false) => Inside("Top"),
            ("Width", true) => Inside("Width"),
            ("Width", false) => LabelSizes.Widest + Gap,
            ("Height", true) => LabelSizes.Line + 8,
            _ => Inside("Height"),
        };
    }

    protected override string Named => (sort, second) switch { (AxisSort.Category, false) => "Horizontal (Category) Axis", (AxisSort.Value, false) => "Vertical (Value) Axis", (AxisSort.Category, _) => "Secondary Horizontal (Category) Axis",
        (AxisSort.Value, _) => "Secondary Vertical (Value) Axis", _ => "Depth (Series) Axis" };

    protected override IReadOnlyList<ShapeLook> Fills => [Axis.Look];

    protected override AutomaticLook Automatic => new(null, Gray);

    protected override IReadOnlyList<DrawingText> Texts => [Axis.Text.TextIn(Book, 10)];

    /// <summary>The number the axis has in the names of its pieces: "Axis 1" is that of the values.</summary>
    public int Number => sort == AxisSort.Series ? 3 : (sort == AxisSort.Value ? 1 : 2) + (second ? 2 : 0);

    protected override void Remove() => Axis.Visible = false;

    public override VbaType Type => Described;
}

/// <summary>TickLabels: the labels of an axis.</summary>
sealed class TickLabelsObject(AxisObject axis) : ChartPiece(axis.Holder)
{
    public static readonly VbaType Described = VbaType.Of<TickLabelsObject>("TickLabels", t =>
    {
        DescribePiece(t, Has.Name | Has.Font | Has.Delete);
        t.Property("NumberFormat As String", o => o.Axis.NumberFormat is { } own ? ChartReferences.FormatTold(own, o.Book) : o.OfCells, (o, value) => o.Axis.NumberFormat = ChartReferences.FormatGiven(value, o.Book, "TickLabels"));
        t.Property("NumberFormatLocal", o => NumberFormat.ToLocal(o.Axis.NumberFormat ?? o.OfCells, o.Book.Culture), (o, value) => o.Axis.NumberFormat = NumberFormat.FromLocal(value.ToText(), o.Book.Culture) ?? throw ExcelErrors.CannotSet("NumberFormatLocal", "TickLabels"));
        t.Property("NumberFormatLinked As Boolean", o => o.Axis.NumberFormat == null, (o, value) => o.Axis.NumberFormat = value.ToBoolean() ? null : o.Axis.NumberFormat ?? o.OfCells);
        t.Property("Orientation As XlTickLabelOrientation", o => o.Axis.Text.Stacked ? -4166 : o.Axis.Text.Rotation switch { null => -4105, 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) =>
            ChartReferences.Turn(o.Axis.Text, value, "TickLabels"));
        t.Property("Offset As Long", o => o.Axis.LabelOffset, (o, value) => o.Axis.LabelOffset = value.ToInt32() is >= 0 and <= 1000 and var percent ? percent : throw ExcelErrors.CannotSet("Offset", "TickLabels"));
        t.Property("Alignment As Long", o => ChartChoices.Alignments.Of(o.Names().LabelAlignment), (o, value) => o.Axis.LabelAlignment = ChartChoices.Alignments.Get(value, "Alignment", "TickLabels"));
        t.Property("MultiLevel As Boolean", o => o.Names().ShowsLevels, (o, value) => o.Axis.ShowsLevels = value.ToBoolean());
        t.Get("Depth As Long", o => o.HasNames ? 1 : 0);
        t.Kept("ReadingOrder As Long", -5002);
        t.Inherits(Shared);
    });

    ChartAxis Axis => axis.Axis;

    /// <summary>The number format of the first cell the axis shows.</summary>
    internal string OfCells => axis.Sort == AxisSort.Value && Chart.Groups.Any(g => g.OnSecondAxis == axis.IsSecond && ChartGroupObject.IsPercent(g.Kind)) ? "0%" : SeriesValues.FormatOf(Sheet, Chart.Series.FirstOrDefault(s => s.OnSecondAxis == axis.IsSecond), axis.Sort == AxisSort.Value ? SeriesPart.Values : SeriesPart.Categories);

    public override VbaObject? Parent => axis;

    /// <summary>Whether the axis has names, not numbers.</summary>
    bool HasNames => axis.Sort != AxisSort.Value && !(axis.Sort == AxisSort.Category && Chart.Groups.Any(g => g.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D));

    ChartAxis Names() => HasNames ? Axis : throw ExcelErrors.NotForIt();

    protected override string Named => In("Axis ", "Achse ") + axis.Number.ToString(CultureInfo.InvariantCulture);

    protected override IReadOnlyList<ShapeLook> Fills => [Axis.Look];

    protected override IReadOnlyList<DrawingText> Texts => [Axis.Text.TextIn(Book, 10)];

    protected override void Remove() => Axis.Labels = TickLabels.None;

    public override VbaType Type => Described;
}

/// <summary>Lines of a chart that have a look and can go: the lines of an axis, those between and beneath the values.</summary>
/// <param name="tint">How much of the black is left of lines between the values, in thousandths of a percent.</param>
sealed class ChartLineObject(ChartPiece owner, string type, Func<Chart, ShapeLook> look, Action<Chart> remove, int tint = 75000) : ChartPiece(owner.Holder)
{
    public static readonly VbaType Grid = VbaType.Of<ChartLineObject>("Gridlines", t => { DescribePiece(t, Has.Name | Has.Border | Has.Delete | Has.Properties); t.Inherits(Shared); }),
        HighLow = LinesOf("HiLoLines"), Drop = LinesOf("DropLines"),
        Series = VbaType.Of<ChartLineObject>("SeriesLines", t => { DescribePiece(t, Has.Name | Has.Border | Has.Delete | Has.Properties); t.Inherits(Shared); }),
        Leader = VbaType.Of<ChartLineObject>("LeaderLines", t => { DescribePiece(t, Has.Border | Has.Delete); t.Inherits(Shared); }), Up = Bars("UpBars"), Down = Bars("DownBars");

    static VbaType LinesOf(string name) => VbaType.Of<ChartLineObject>(name, t => { DescribePiece(t, Has.Name | Has.Border | Has.Delete); t.Inherits(Shared); });

    static VbaType Bars(string name) => VbaType.Of<ChartLineObject>(name, t => { DescribePiece(t, Has.Look | Has.Delete | Has.Properties); t.Inherits(Shared); });

    public override VbaObject? Parent => owner;

    protected override string Named => type switch { "HiLoLines" => "High-Low Lines", "DropLines" => "Drop Lines", "SeriesLines" => "Series Lines", "UpBars" => "Up Bars", "DownBars" => "Down Bars", _ => type };

    protected override IReadOnlyList<ShapeLook> Fills => [look(Chart)];

    protected override AutomaticLook Automatic => type switch { "Gridlines" => new(null, ColorOf("tx1", tint)), "UpBars" => new(ColorOf("bg1"), 0), "DownBars" => new(0, 0), _ => new(null, 0) };

    protected override void Remove() => remove(Chart);

    public override VbaType Type => type switch { "Gridlines" => Grid, "HiLoLines" => HighLow, "DropLines" => Drop, "SeriesLines" => Series, "LeaderLines" => Leader, "UpBars" => Up, _ => Down };
}
