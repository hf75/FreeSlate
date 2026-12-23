using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>A piece of a chart with a text of its own that stands somewhere: a title, a label.</summary>
abstract class ChartWords(ChartObject chart) : ChartPiece(chart)
{
    /// <summary>The text that is shown.</summary>
    protected abstract string Text { get; set; }

    /// <summary>The cell whose text it shows, with an equals sign; null for a text of its own. A text without an equals sign takes the cell's place.</summary>
    protected abstract string? Formula { get; set; }

    /// <summary>How its letters look and stand.</summary>
    protected abstract ChartText Letters { get; }

    /// <summary>The place it was put at; null where the chart lays it out.</summary>
    protected virtual ChartPlace? Place
    {
        get => null;
        set => throw ExcelErrors.NotDone("the place of a piece of this kind");
    }

    /// <summary>Where the chart puts it by itself, in points, by a rough reckoning.</summary>
    protected virtual (double Left, double Top) Usual => (0, 0);

    /// <summary>The size of its letters where nothing is said of them.</summary>
    protected virtual double Size => 10;

    protected override IReadOnlyList<DrawingText> Texts => [Letters.TextIn(Book, Size, () => Text = Text)];

    /// <summary>How large the text is, by letters of a usual width: Excel measures them.</summary>
    protected (double Width, double Height) Extent
    {
        get
        {
            var size = Letters.FontSize ?? Size;
            var lines = Text.Split('\n');
            return (lines.Max(l => l.Length) * size * 0.52 + 14.4, lines.Length * size * 1.2 + 7.2);
        }
    }

    protected static void DescribeWords<T>(VbaTypeBuilder<T> t) where T : ChartWords
    {
        t.Property("Text As String", o => o.Text, (o, value) => o.Say(value.ToText()));
        t.Property("Caption As String", o => o.Text, (o, value) => o.Say(value.ToText()));
        t.Get("Characters([Start], [Length]) As Characters", (o, a) => DrawnCharactersObject.Of(o, o.Book, o.Texts, a));
        foreach (var (name, style) in new[] { ("Formula", ReferenceStyle.A1), ("FormulaR1C1", ReferenceStyle.R1C1), ("FormulaLocal", ReferenceStyle.A1), ("FormulaR1C1Local", ReferenceStyle.R1C1) })
            t.Property(name + " As String", o => o.Formula is { } formula ? ChartReferences.Told(o.Sheet, formula, style) : o.Text, (o, value) => o.Say(value.ToText()));
        t.Property("Left As Double", o => o.Place is { } place ? place.Left * o.Wide - Inset : o.Usual.Left, (o, value) => o.Move(value.ToDouble(), null));
        t.Property("Top As Double", o => o.Place is { } place ? place.Top * o.High - Inset : o.Usual.Top, (o, value) => o.Move(null, value.ToDouble()));
        t.Property("Orientation", o => o.Letters.Stacked ? -4166 : o.Letters.Rotation switch { null or 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) => ChartReferences.Turn(o.Letters, value, o.Type.Name));
        t.Kept("HorizontalAlignment", -4108);
        t.Kept("VerticalAlignment", -4108);
        t.Kept("ReadingOrder As Long", -5002);
    }

    protected static void DescribeSize<T>(VbaTypeBuilder<T> t) where T : ChartWords
    {
        t.Get("Width As Double", o => o.Extent.Width);
        t.Get("Height As Double", o => o.Extent.Height);
        t.Property("Position As XlChartElementPosition", o => o.Place == null ? -4105 : -4114, (o, value) =>
        {
            if (value.ToInt32() == -4105)
                o.Place = null;
        });
    }

    /// <summary>A text, or with an equals sign the cell to take it from.</summary>
    void Say(string text)
    {
        if (text.Length > 1 && text[0] == '=')
            Formula = ChartReferences.Read(Sheet, text);
        else
            Text = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
    }

    void Move(double? left, double? top)
    {
        var before = Place is { } place ? (Left: place.Left * Wide - Inset, Top: place.Top * High - Inset) : Usual;
        Place = new ChartPlace(Part((left ?? before.Left) + Inset, Wide), Part((top ?? before.Top) + Inset, High));
    }
}

/// <summary>ChartTitle: the title of a chart.</summary>
sealed class ChartTitleObject(ChartObject chart) : ChartWords(chart)
{
    public static readonly VbaType Described = VbaType.Of<ChartTitleObject>("ChartTitle", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Property("IncludeInLayout As Boolean", o => !o.Chart.TitleOverlay, (o, value) => o.Chart.TitleOverlay = !value.ToBoolean());
        t.Inherits(Shared);
    });

    protected override string Named => "Title";

    protected override string Text { get => Chart.TitleShown; set => Chart.Title = value; }

    protected override string? Formula { get => Chart.TitleFormula; set => Chart.TitleFormula = value; }

    protected override ChartText Letters => Chart.TitleText;

    protected override double Size => 18;

    protected override ChartPlace? Place { get => Chart.TitlePlace; set => Chart.TitlePlace = value; }

    protected override (double Left, double Top) Usual => (Math.Max(0, (Wide - Extent.Width) / 2 - Inset), 2);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.TitleLook];

    protected override void Remove() => Chart.Title = null;

    public override VbaType Type => Described;
}

/// <summary>AxisTitle: the title of an axis.</summary>
sealed class AxisTitleObject(AxisObject axis) : ChartWords(axis.Holder)
{
    public static readonly VbaType Described = VbaType.Of<AxisTitleObject>("AxisTitle", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Kept("IncludeInLayout As Boolean", true);
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => axis;

    protected override string Named => "Axis Title";

    protected override string Text { get => axis.Axis.Title ?? ""; set => axis.Axis.Title = value; }

    protected override string? Formula { get => axis.Axis.TitleFormula; set => axis.Axis.TitleFormula = value; }

    protected override ChartText Letters => axis.Axis.TitleText;

    protected override ChartPlace? Place { get => axis.Axis.TitlePlace; set => axis.Axis.TitlePlace = value; }

    protected override (double Left, double Top) Usual => axis.IsAcross ? (Math.Max(0, (Wide - Extent.Width) / 2), High - Extent.Height - 8) : (4, Math.Max(0, (High - Extent.Width) / 2));

    protected override IReadOnlyList<ShapeLook> Fills => [axis.Axis.TitleLook];

    protected override void Remove() => axis.Axis.Title = null;

    public override VbaType Type => Described;
}

/// <summary>DisplayUnitLabel: what an axis says of the unit its numbers are in.</summary>
sealed class DisplayUnitObject(AxisObject axis) : ChartWords(axis.Holder)
{
    public static readonly VbaType Described = VbaType.Of<DisplayUnitObject>("DisplayUnitLabel", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => axis;

    protected override string Named => "Display Units Label";

    protected override string Text
    {
        get => axis.Axis.DisplayUnitText is { } text && text.TextIn(Book, 10).Text is { Length: > 0 } said ? said : axis.Axis.DisplayUnit is { } unit ? AxisObject.UnitWords(Book, unit) : "";
        set
        {
            var text = axis.Axis.DisplayUnitText.TextIn(Book, 10);
            text.Replace(0, text.Length, value);
        }
    }

    protected override string? Formula { get => null; set => throw ExcelErrors.CannotSet("Formula", "DisplayUnitLabel"); }

    protected override ChartText Letters => axis.Axis.DisplayUnitText;

    protected override IReadOnlyList<ShapeLook> Fills => [axis.Axis.DisplayUnitLook];

    protected override void Remove() => axis.Axis.DisplayUnitLabel = false;

    public override VbaType Type => Described;
}

/// <summary>Legend: what tells the series of a chart apart.</summary>
sealed class LegendObject(ChartObject chart) : ChartPiece(chart)
{
    public static readonly VbaType Described = VbaType.Of<LegendObject>("Legend", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        t.Property("Position As XlLegendPosition", o => o.Chart.LegendPlace != null ? -4161 : ChartChoices.LegendPlaces.Of(o.Chart.Legend ?? throw ExcelErrors.Failed()), (o, value) =>
        {
            o.Chart.LegendPlace = null;
            o.Chart.Legend = ChartChoices.LegendPlaces.Get(value, "Position", "Legend");
        });
        t.Property("IncludeInLayout As Boolean", o => !o.Chart.LegendOverlay, (o, value) => o.Chart.LegendOverlay = !value.ToBoolean());
        t.Property("Left As Double", o => o.Box.Left, (o, value) => o.Move(o.Box with { Left = value.ToDouble() }, false));
        t.Property("Top As Double", o => o.Box.Top, (o, value) => o.Move(o.Box with { Top = value.ToDouble() }, false));
        t.Property("Width As Double", o => o.Box.Width, (o, value) => o.Move(o.Box with { Width = value.ToDouble() }, true));
        t.Property("Height As Double", o => o.Box.Height, (o, value) => o.Move(o.Box with { Height = value.ToDouble() }, true));
        t.Method("LegendEntries([Index]) As Object", (o, a) => LegendEntriesObject.Of(o, a));
        t.Method("Clear", o => o.Clear());
        t.Inherits(Shared);
    });

    protected override string Named => "Legend";

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.LegendLook];

    protected override IReadOnlyList<DrawingText> Texts => [Chart.LegendText.TextIn(Book, 10)];

    protected override void Remove() => Chart.Legend = null;

    /// <summary>What the legend shows: the names of the series, or of the points of a pie, by letters of a usual width.</summary>
    internal static List<string> Entries(Chart chart)
    {
        var names = new List<string>();
        if (chart.Series is [var only] && chart.Groups is [{ VariesColors: true }] && only.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded)
        {
            names.AddRange(SeriesValues.Of(chart.Sheet, only, SeriesPart.Categories).Select(v => v.ToText()));
            return names;
        }
        names.AddRange(chart.Series.Select(s => s.Name.Length > 0 ? s.Name : "Series 1"));
        foreach (var series in chart.Series)
            names.AddRange(series.Trendlines.Select(line => line.Name ?? $"Linear ({series.Name})"));
        return names;
    }

    /// <summary>The size of the legend, by letters of a usual width.</summary>
    internal static (double Width, double Height) SizeOf(Chart chart, double wide, double high)
    {
        var size = chart.LegendText.FontSize ?? 9;
        var names = Entries(chart);
        var (most, count) = (names.Select(n => n.Length).DefaultIfEmpty(4).Max(), Math.Max(1, names.Count));
        if (chart.Legend is LegendPosition.Bottom or LegendPosition.Top)
        {
            var all = names.Sum(n => n.Length * size * 0.52 + 24);
            var rows = Math.Max(1, (int)Math.Ceiling(all / Math.Max(1, wide * 0.9)));
            return (Math.Min(all, wide * 0.9), rows * size * 1.6 + 4);
        }
        return (Math.Min(most * size * 0.52 + 28, wide * 0.4), Math.Min(count * size * 1.8 + 4, high * 0.9));
    }

    (double Left, double Top, double Width, double Height) Box
    {
        get
        {
            var (width, height) = SizeOf(Chart, Wide, High);
            if (Chart.LegendPlace is { } said)
                return InPoints(said, width, height);
            return Chart.Legend switch
            {
                LegendPosition.Bottom => ((Wide - width) / 2 - Inset, High - height - 10, width, height),
                LegendPosition.Top => ((Wide - width) / 2 - Inset, Chart.HasTitle ? 34 : 6, width, height),
                LegendPosition.Left => (4, (High - height) / 2 - Inset, width, height),
                LegendPosition.TopRight => (Wide - width - 12, 6, width, height),
                _ => (Wide - width - 12, (High - height) / 2 - Inset, width, height),
            };
        }
    }

    void Move((double Left, double Top, double Width, double Height) box, bool sized) => Chart.LegendPlace = new ChartPlace(Part(box.Left + Inset, Wide), Part(box.Top + Inset, High),
        sized || Chart.LegendPlace?.Width != null ? Part(box.Width, Wide) : null, sized || Chart.LegendPlace?.Height != null ? Part(box.Height, High) : null);

    public override VbaType Type => Described;
}

/// <summary>LegendEntries: the lines of a legend.</summary>
sealed class LegendEntriesObject(LegendObject legend) : SheetPart(legend.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<LegendEntriesObject>("LegendEntries", t =>
    {
        t.Collection<LegendEntriesObject>("LegendEntry", o => o.Shown.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    /// <summary>The places of the entries that are shown, among all the legend could show.</summary>
    List<int> Shown
    {
        get
        {
            var hidden = legend.Chart.HiddenLegendEntries;
            return [.. Enumerable.Range(0, LegendObject.Entries(legend.Chart).Count).Where(i => !hidden.Contains(i))];
        }
    }

    VbaValue Find(VbaValue index) => ArgumentReading.Place(index, Shown.Count) is >= 0 and var place ? new LegendEntryObject(legend, Shown[place], place) : throw ExcelErrors.CannotGet("LegendEntries", "Legend");

    public static VbaValue Of(LegendObject legend, VbaArguments a) => new LegendEntriesObject(legend) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => legend;

    public override VbaType Type => Described;
}

/// <summary>LegendEntry: a line of a legend, by its place among all the legend could show.</summary>
sealed class LegendEntryObject(LegendObject legend, int entry, int shown) : ChartPiece(legend.Holder)
{
    public static readonly VbaType Described = VbaType.Of<LegendEntryObject>("LegendEntry", t =>
    {
        DescribePiece(t, Has.Font | Has.Delete);
        t.Get("Index As Long", o => o.Place + 1);
        t.Get("LegendKey As LegendKey", o => new LegendKeyObject(o));
        t.Refused("Left, Top, Width, Height", "are what Excel measures of the letters of a legend");
        t.Inherits(Shared);
    });

    int Place => shown;

    public int Entry => entry;

    public override VbaObject? Parent => legend;

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.LegendLook];

    protected override IReadOnlyList<DrawingText> Texts => [Chart.LegendText.TextIn(Book, 10)];

    protected override void Remove() => Chart.HiddenLegendEntries = [.. Chart.HiddenLegendEntries, entry];

    public override VbaType Type => Described;
}

/// <summary>LegendKey: the sign of a series in the legend, which looks as the series does.</summary>
sealed class LegendKeyObject(LegendEntryObject entry) : ChartPiece(entry.Holder)
{
    public static readonly VbaType Described = VbaType.Of<LegendKeyObject>("LegendKey", t =>
    {
        DescribePiece(t, Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete);
        foreach (var name in new[] { "InvertIfNegative As Boolean", "MarkerBackgroundColor As Long", "MarkerBackgroundColorIndex As XlColorIndex", "MarkerForegroundColor As Long", "MarkerForegroundColorIndex As XlColorIndex",
            "MarkerSize As Long", "MarkerStyle As XlMarkerStyle", "Smooth As Boolean" })
        {
            var member = name.Split(' ')[0];
            t.Property(name, o => o.Series.Call(member), (o, value) => o.Series.Let(member, value));
        }
        t.Refused("PictureType, PictureUnit, PictureUnit2", "is not done for the fills of charts");
        t.Refused("Left, Top, Width, Height", "are what Excel measures of the letters of a legend");
        t.Inherits(Shared);
    });

    SeriesObject Series => Chart.Series is var all && entry.Entry < all.Count ? new SeriesObject(Holder, all[entry.Entry]) : throw ExcelErrors.Failed();

    public override VbaObject? Parent => entry;

    protected override IReadOnlyList<ShapeLook> Fills => Chart.Series is var all && entry.Entry < all.Count ? [all[entry.Entry].Look] : [];

    protected override void Remove() => Chart.HiddenLegendEntries = [.. Chart.HiddenLegendEntries, entry.Entry];

    public override VbaType Type => Described;
}
