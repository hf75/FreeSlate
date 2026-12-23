using System.Globalization;
using FreeSlate.Vba;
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

    IEnumerable<AxisObject> All => new[] { (1, 1), (2, 1), (1, 2), (2, 2), (3, 1) }.Where(p => Of(chart.Chart, (AxisSort)p.Item1, p.Item2 == 2) is { Visible: true }).Select(p => new AxisObject(chart, (AxisSort)p.Item1, p.Item2 == 2));

    /// <summary>An axis of the engine; null where the chart has none of the kind.</summary>
    public static ChartAxis? Of(Chart chart, AxisSort sort, bool second) => sort switch
    {
        AxisSort.Category => second ? chart.SecondCategoryAxis : chart.CategoryAxis,
        AxisSort.Value => second ? chart.SecondValueAxis : chart.ValueAxis,
        _ => second ? null : chart.SeriesAxis,
    };

    /// <summary>What a chart gives for "Axes(xlValue)": an axis that is not shown raises error 1004.</summary>
    public static AxisObject Find(ChartObject chart, int type, int group) => type is >= 1 and <= 3 && group is 1 or 2 && Of(chart.Chart, (AxisSort)type, group == 2) is { Visible: true }
        ? new AxisObject(chart, (AxisSort)type, group == 2) : throw ExcelErrors.MethodFailed("Axes", "Chart");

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
        t.Property("ScaleType As XlScaleType", o => o.Axis.LogBase == null ? -4132 : -4133, (o, value) => o.Valued("ScaleType").LogBase = value.ToInt32() switch { -4132 => null, -4133 => o.Axis.LogBase ?? 10, _ => throw ExcelErrors.CannotSet("ScaleType", "Axis") });
        t.Property("LogBase As Double", o => o.Axis.LogBase ?? 10, (o, value) => o.Valued("LogBase").LogBase = value.ToDouble());
        t.Property("ReversePlotOrder As Boolean", o => o.Axis.Reversed, (o, value) => o.Axis.Reversed = value.ToBoolean());

        // Where the other axis crosses it. The engine says it of the axis that is crossed.
        t.Property("Crosses As XlAxisCrosses", o => o.Axis.CrossesAtMaximum ? 2 : o.Axis.CrossesAt == null ? -4105 : -4114, (o, value) =>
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
                    o.Axis.CrossesAt = o.Sort == AxisSort.Category ? 1 : o.Scale().Min;
                    break;
                case -4114:
                    o.Axis.CrossesAt ??= o.Sort == AxisSort.Category ? 1 : 0;
                    break;
                default:
                    throw ExcelErrors.CannotSet("Crosses", "Axis");
            }
        });
        t.Property("CrossesAt As Double", o => o.Axis.CrossesAt ?? (o.Sort == AxisSort.Category ? 1 : o.Axis.CrossesAtMaximum ? o.Scale().Max : Math.Max(0, o.Scale().Min)), (o, value) => o.Axis.CrossesAt = value.ToDouble());
        t.Property("AxisBetweenCategories As Boolean", o => o.Categorical("AxisBetweenCategories").BetweenMarks, (o, value) => o.Categorical("AxisBetweenCategories").BetweenMarks = value.ToBoolean());

        // Marks and labels.
        t.Property("MajorTickMark As XlTickMark", o => ChartChoices.Ticks.Of(o.Axis.MajorTicks), (o, value) => o.Axis.MajorTicks = ChartChoices.Ticks.Get(value, "MajorTickMark", "Axis"));
        t.Property("MinorTickMark As XlTickMark", o => ChartChoices.Ticks.Of(o.Axis.MinorTicks), (o, value) => o.Axis.MinorTicks = ChartChoices.Ticks.Get(value, "MinorTickMark", "Axis"));
        t.Property("TickLabelPosition As XlTickLabelPosition", o => ChartChoices.TickPlaces.Of(o.Axis.Labels), (o, value) => o.Axis.Labels = ChartChoices.TickPlaces.Get(value, "TickLabelPosition", "Axis"));
        t.Get("TickLabels As TickLabels", o => new TickLabelsObject(o));
        t.Property("TickLabelSpacing As Long", o => o.Categorical("TickLabelSpacing").LabelEvery ?? 1, (o, value) => o.Categorical("TickLabelSpacing").LabelEvery = Spaced(value, "TickLabelSpacing"));
        t.Property("TickLabelSpacingIsAuto As Boolean", o => o.Categorical("TickLabelSpacingIsAuto").LabelEvery == null, (o, value) => o.Categorical("TickLabelSpacingIsAuto").LabelEvery = value.ToBoolean() ? null : o.Axis.LabelEvery ?? 1);
        t.Property("TickMarkSpacing As Long", o => o.Categorical("TickMarkSpacing").MarkEvery ?? 1, (o, value) => o.Categorical("TickMarkSpacing").MarkEvery = Spaced(value, "TickMarkSpacing"));

        // Its title and its lines.
        t.Property("HasTitle As Boolean", o => o.Axis.HasTitle, (o, value) =>
        {
            if (value.ToBoolean())
                o.Axis.MakeTitle();
            else
                o.Axis.Title = null;
        });
        t.Get("AxisTitle As AxisTitle", o => o.Axis.HasTitle ? new AxisTitleObject(o) : throw ExcelErrors.CannotGet("AxisTitle", "Axis"));
        t.Property("HasMajorGridlines As Boolean", o => o.Axis.GridLines, (o, value) => o.Axis.GridLines = value.ToBoolean());
        t.Property("HasMinorGridlines As Boolean", o => o.Axis.MinorGridLines, (o, value) => o.Axis.MinorGridLines = value.ToBoolean());
        t.Get("MajorGridlines As Gridlines", o => o.Axis.GridLines ? new ChartLineObject(o, "Gridlines", _ => o.Axis.GridLineLook, _ => o.Axis.GridLines = false) : throw ExcelErrors.CannotGet("MajorGridlines", "Axis"));
        t.Get("MinorGridlines As Gridlines", o => o.Axis.MinorGridLines ? new ChartLineObject(o, "Gridlines", _ => o.Axis.MinorGridLineLook, _ => o.Axis.MinorGridLines = false) : throw ExcelErrors.CannotGet("MinorGridlines", "Axis"));

        // The categories.
        t.Property("CategoryNames", o => ChartReferences.Array(SeriesValues.Of(o.Sheet, o.Leading, SeriesPart.Categories)), (o, value) => new SeriesObject(o.Holder, o.Leading).Let("XValues", value));
        t.TakesObjects("CategoryNames");
        t.Property("CategoryType As XlCategoryType", o => ChartChoices.Categories.Of(o.Categorical("CategoryType").Kind), (o, value) => o.Categorical("CategoryType").Kind = ChartChoices.Categories.Get(value, "CategoryType", "Axis"));
        t.Property("BaseUnit As XlTimeUnit", o => ChartChoices.Times.Of(o.Categorical("BaseUnit").BaseUnit ?? AxisTimeUnit.Days), (o, value) => o.Categorical("BaseUnit").BaseUnit = ChartChoices.Times.Get(value, "BaseUnit", "Axis"));
        t.Property("BaseUnitIsAuto As Boolean", o => o.Categorical("BaseUnitIsAuto").BaseUnit == null, (o, value) => o.Categorical("BaseUnitIsAuto").BaseUnit = value.ToBoolean() ? null : o.Axis.BaseUnit ?? AxisTimeUnit.Days);
        t.Property("MajorUnitScale As XlTimeUnit", o => ChartChoices.Times.Of(o.Categorical("MajorUnitScale").MajorTimeUnit), (o, value) => o.Categorical("MajorUnitScale").MajorTimeUnit = ChartChoices.Times.Get(value, "MajorUnitScale", "Axis"));
        t.Property("MinorUnitScale As XlTimeUnit", o => ChartChoices.Times.Of(o.Categorical("MinorUnitScale").MinorTimeUnit), (o, value) => o.Categorical("MinorUnitScale").MinorTimeUnit = ChartChoices.Times.Get(value, "MinorUnitScale", "Axis"));
        t.Refused("CategorySortOrder", "is not done here");

        // The unit its numbers are told in.
        t.Property("DisplayUnit As XlDisplayUnit", o => o.Axis.DisplayUnit is not { } unit ? -4142 : Array.IndexOf(ChartChoices.Units, unit) is >= 0 and var place ? place == 8 ? -10 : -2 - place : -4114, (o, value) =>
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
        t.Property("DisplayUnitCustom As Double", o => o.Axis.DisplayUnit ?? 1, (o, value) => o.Valued("DisplayUnitCustom").DisplayUnit = value.ToDouble());
        t.Property("HasDisplayUnitLabel As Boolean", o => o.Axis.DisplayUnitLabel, (o, value) => o.Valued("HasDisplayUnitLabel").DisplayUnitLabel = value.ToBoolean());
        t.Get("DisplayUnitLabel As DisplayUnitLabel", o => o.Axis.DisplayUnitLabel ? new DisplayUnitObject(o) : throw ExcelErrors.CannotGet("DisplayUnitLabel", "Axis"));

        // Its place, along the plot area.
        foreach (var name in new[] { "Left", "Top", "Width", "Height" })
            t.Get(name + " As Double", o => o.Box(name));
        t.Inherits(Shared);

        void Scaled(string name, Func<ChartAxis, double?> read, Action<ChartAxis, double?> write, Func<Pptx.Charts.AxisScale, double> found)
        {
            t.Property(name + " As Double", o => read(o.Scalable(name)) ?? found(o.Scale()), (o, value) =>
            {
                var number = value.ToDouble();
                if (name.EndsWith("Unit", StringComparison.Ordinal) && !(number > 0))
                    throw ExcelErrors.CannotSet(name, "Axis");
                write(o.Scalable(name), number);
            });
            t.Property(name + "IsAuto As Boolean", o => read(o.Scalable(name + "IsAuto")) == null, (o, value) =>
            {
                var axis = o.Scalable(name + "IsAuto");
                write(axis, value.ToBoolean() ? null : read(axis) ?? found(o.Scale()));
            });
        }
    });

    static int Spaced(VbaValue value, string member) => value.ToInt32() is >= 1 and <= 31999 and var every ? every : throw ExcelErrors.CannotSet(member, "Axis");

    public AxisSort Sort => sort;

    public bool IsSecond => second;

    public ChartAxis Axis => AxesObject.Of(Chart, sort, second) ?? throw ExcelErrors.Failed();

    /// <summary>Whether the axis runs from left to right: that of the categories, but in bars that of the values.</summary>
    public bool IsAcross => Chart.Groups.Any(g => g.Kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent) == (sort == AxisSort.Value);

    /// <summary>Whether its places are numbers: the values, and both axes of points.</summary>
    bool IsNumbers => sort == AxisSort.Value || sort == AxisSort.Category && Chart.Groups.Any(g => g.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D);

    /// <summary>The axis for a setting only those of numbers have, and, for the ends and the units, those of dates.</summary>
    ChartAxis Scalable(string member) => IsNumbers || sort == AxisSort.Category && Axis.ShowsDates ? Axis : throw ExcelErrors.CannotGet(member, "Axis");

    ChartAxis Valued(string member) => IsNumbers ? Axis : throw ExcelErrors.CannotSet(member, "Axis");

    ChartAxis Categorical(string member) => !IsNumbers ? Axis : throw ExcelErrors.CannotGet(member, "Axis");

    /// <summary>The series that gives the axis its categories.</summary>
    ChartSeries Leading => Chart.Series.FirstOrDefault(s => s.OnSecondAxis == second) ?? Chart.Series.FirstOrDefault() ?? throw ExcelErrors.Failed();

    /// <summary>
    /// The scale the chart finds for the values, by the rules it is drawn with. How many steps there are depends on the room, which is reckoned here from the height of the chart: where a letter's height
    /// decides between two steps, Excel's may be the other.
    /// </summary>
    public Pptx.Charts.AxisScale Scale()
    {
        var chart = Chart;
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
        var size = axis.Text.FontSize ?? 9;
        var room = IsAcross ? (Wide - 60) / (3.78 * size) : (High - (chart.HasTitle ? 28 : 0) - 40) / (size * 1.35) - 2;
        var model = new Pptx.Charts.ChartAxis { Element = axis.Element, Min = axis.Minimum, Max = axis.Maximum, MajorUnit = axis.MajorUnit, MinorUnit = axis.MinorUnit, LogBase = axis.LogBase };
        return Pptx.Charts.AxisScaling.Compute(least, most, model, Math.Clamp((int)Math.Floor(room), 1, 10), percent);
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

    double Box(string side)
    {
        var plot = new PlotAreaObject(Holder);
        double Inside(string name) => plot.Call("Inside" + name).ToDouble();
        return (side, IsAcross) switch
        {
            ("Left", true) => Inside("Left"),
            ("Left", false) => second ? Inside("Left") + Inside("Width") : Inside("Left") - 24,
            ("Top", true) => second ? Inside("Top") - 18 : Inside("Top") + Inside("Height"),
            ("Top", false) => Inside("Top"),
            ("Width", true) => Inside("Width"),
            ("Width", false) => 24,
            ("Height", true) => 18,
            _ => Inside("Height"),
        };
    }

    protected override string Named => (sort, second) switch { (AxisSort.Category, false) => "Horizontal (Category) Axis", (AxisSort.Value, false) => "Vertical (Value) Axis", (AxisSort.Category, _) => "Secondary Horizontal (Category) Axis",
        (AxisSort.Value, _) => "Secondary Vertical (Value) Axis", _ => "Depth (Series) Axis" };

    protected override IReadOnlyList<ShapeLook> Fills => [Axis.Look];

    protected override IReadOnlyList<DrawingText> Texts => [Axis.Text.TextIn(Book, 10)];

    protected override void Remove() => Axis.Visible = false;

    public override VbaType Type => Described;
}

/// <summary>TickLabels: the labels of an axis.</summary>
sealed class TickLabelsObject(AxisObject axis) : ChartPiece(axis.Holder)
{
    public static readonly VbaType Described = VbaType.Of<TickLabelsObject>("TickLabels", t =>
    {
        DescribePiece(t, Has.Name | Has.Font | Has.Delete);
        t.Property("NumberFormat As String", o => o.Axis.NumberFormat ?? o.OfCells, (o, value) => o.Axis.NumberFormat = value.ToText());
        t.Property("NumberFormatLocal", o => NumberFormat.ToLocal(o.Axis.NumberFormat ?? o.OfCells, o.Book.Culture), (o, value) => o.Axis.NumberFormat = NumberFormat.FromLocal(value.ToText(), o.Book.Culture) ?? throw ExcelErrors.CannotSet("NumberFormatLocal", "TickLabels"));
        t.Property("NumberFormatLinked As Boolean", o => o.Axis.NumberFormat == null, (o, value) => o.Axis.NumberFormat = value.ToBoolean() ? null : o.Axis.NumberFormat ?? o.OfCells);
        t.Property("Orientation As XlTickLabelOrientation", o => o.Axis.Text.Stacked ? -4166 : o.Axis.Text.Rotation switch { null => -4105, 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) =>
            ChartReferences.Turn(o.Axis.Text, value, "TickLabels"));
        t.Property("Offset As Long", o => o.Axis.LabelOffset, (o, value) => o.Axis.LabelOffset = value.ToInt32() is >= 0 and <= 1000 and var percent ? percent : throw ExcelErrors.CannotSet("Offset", "TickLabels"));
        t.Property("Alignment As Long", o => ChartChoices.Alignments.Of(o.Axis.LabelAlignment), (o, value) => o.Axis.LabelAlignment = ChartChoices.Alignments.Get(value, "Alignment", "TickLabels"));
        t.Property("MultiLevel As Boolean", o => o.Axis.ShowsLevels, (o, value) => o.Axis.ShowsLevels = value.ToBoolean());
        t.Get("Depth As Long", _ => 1);
        t.Kept("ReadingOrder As Long", -5002);
        t.Inherits(Shared);
    });

    ChartAxis Axis => axis.Axis;

    /// <summary>The number format of the first cell the axis shows.</summary>
    string OfCells => SeriesValues.FormatOf(Sheet, Chart.Series.FirstOrDefault(s => s.OnSecondAxis == axis.IsSecond), axis.Sort == AxisSort.Value ? SeriesPart.Values : SeriesPart.Categories);

    public override VbaObject? Parent => axis;

    protected override string Named => "Axis Labels";

    protected override IReadOnlyList<ShapeLook> Fills => [Axis.Look];

    protected override IReadOnlyList<DrawingText> Texts => [Axis.Text.TextIn(Book, 10)];

    protected override void Remove() => Axis.Labels = TickLabels.None;

    public override VbaType Type => Described;
}

/// <summary>Lines of a chart that have a look and can go: the lines of an axis, those between and beneath the values.</summary>
sealed class ChartLineObject(ChartPiece owner, string type, Func<Chart, ShapeLook> look, Action<Chart> remove) : ChartPiece(owner.Holder)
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

    protected override void Remove() => remove(Chart);

    public override VbaType Type => type switch { "Gridlines" => Grid, "HiLoLines" => HighLow, "DropLines" => Drop, "SeriesLines" => Series, "LeaderLines" => Leader, "UpBars" => Up, _ => Down };
}
