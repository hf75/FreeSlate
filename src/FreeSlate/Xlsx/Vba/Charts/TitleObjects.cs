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

    /// <summary>What of the drawn chart it is.</summary>
    protected virtual ChartPart? Drawn => null;

    /// <summary>Where the chart puts it by itself, in points.</summary>
    protected virtual (double Left, double Top) Usual => Drawn is { } part ? (part.Left - Inset, part.Top - Inset) : (0, 0);

    /// <summary>The size of its letters where nothing is said of them.</summary>
    protected virtual double Size => 10;

    /// <summary>Whether they are bold then, as those of titles are.</summary>
    protected virtual bool Bold => false;

    protected override IReadOnlyList<DrawingText> Texts => [Letters.TextIn(Book, Size, () => Text = Text, Bold)];

    /// <summary>How large the text is with the room around it (measured: "Sold" in bold letters of 18 points is 39 by 25).</summary>
    protected virtual (double Width, double Height) Extent
    {
        get
        {
            if (Drawn is { } part)
                return (part.Width, part.Height);
            // The name of the only series stands there without a title in the chart.
            var (size, letters) = this is ChartTitleObject && !Chart.HasTitle ? (Size, Book.DrawingColors.Theme.MinorLatin) : (Letters.FontSize ?? Size, Letters.FamilyIn(Book));
            var lines = Text.Split('\n');
            return (lines.Max(l => WidthOf(l, letters, size, Bold)) + 7, lines.Length * LineOf(size) + 3);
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
        t.Property("Orientation", o => o.Letters.Stacked ? -4166 : o.Letters.Rotation switch { null or 0 => -4128, 90 => -4171, -90 => -4170, { } degrees => degrees }, (o, value) => ChartReferences.Turn(o.Letters, value));
        ChartReferences.Aligned(t, o => o.Letters);
    }

    protected static void DescribeSize<T>(VbaTypeBuilder<T> t) where T : ChartWords
    {
        t.Get("Width As Double", o => o.Extent.Width);
        t.Get("Height As Double", o => o.Extent.Height);
        t.Property("Position As XlChartElementPosition", o => o.Place == null ? -4105 : -4114, (o, value) =>
        {
            if (value.ToInt32() == -4105)
                o.Place = null;
            else if (o.Place == null)
                o.Move(null, null);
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
    internal override (int Element, int First, int Second)? Picked => (4, 0, 0);

    public static readonly VbaType Described = VbaType.Of<ChartTitleObject>("ChartTitle", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Property("IncludeInLayout As Boolean", o => !o.Chart.TitleOverlay, (o, value) => o.Chart.TitleOverlay = !value.ToBoolean());
        t.Inherits(Shared);
    });

    protected override string Named => In("Title", "Titel");

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    /// <summary>The words: of a cell what it says now, of a chart without a title the name of the series it would have for one. No words are no title (measured).</summary>
    protected override string Text
    {
        get => Chart.TitleFormula is { } cell ? ChartReferences.WordsOf(Sheet, cell) ?? Chart.TitleShown : !Chart.HasTitle && Chart.Namer is { } namer ? new SeriesObject(Holder, namer).Call("Name").ToText() : Chart.TitleShown;
        set => Chart.Title = value.Length > 0 ? value : null;
    }

    protected override string? Formula { get => Chart.TitleFormula; set => Chart.TitleFormula = value; }

    protected override ChartText Letters => Chart.TitleText;

    protected override double Size => 18;

    protected override bool Bold => true;

    protected override ChartPlace? Place { get => Chart.TitlePlace; set => Chart.TitlePlace = value; }

    protected override ChartPart? Drawn => Laid(ChartPartKind.Title);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.TitleLook];

    protected override void Remove() => Chart.Title = null;

    public override VbaType Type => Described;
}

/// <summary>AxisTitle: the title of an axis.</summary>
sealed class AxisTitleObject(AxisObject axis) : ChartWords(axis.Holder)
{
    internal override (int Element, int First, int Second)? Picked => axis.Told(17);

    public static readonly VbaType Described = VbaType.Of<AxisTitleObject>("AxisTitle", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Kept("IncludeInLayout As Boolean", true);
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => axis;

    /// <summary>An axis gives its title whether it has one or not; without one it is as good as deleted (measured).</summary>
    internal override void Reach(VbaTypeMember member)
    {
        if (AxesObject.Of(Chart, axis.Sort, axis.IsSecond) is not { HasTitle: true })
            throw ExcelErrors.Deleted();
    }

    protected override string Named => In("Text Axis ", "Text Achse ") + axis.Number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    protected override string Text { get => axis.Axis.TitleFormula is { } cell ? ChartReferences.WordsOf(Sheet, cell) ?? axis.Axis.Title ?? "" : axis.Axis.Title ?? ""; set => axis.Axis.Title = value.Length > 0 ? value : null; }

    protected override bool Bold => true;

    protected override string? Formula { get => axis.Axis.TitleFormula; set => axis.Axis.TitleFormula = value; }

    protected override ChartText Letters => axis.Axis.TitleText;

    protected override ChartPlace? Place { get => axis.Axis.TitlePlace; set => axis.Axis.TitlePlace = value; }

    protected override ChartPart? Drawn => Laid(ChartPartKind.AxisTitle, axis.Axis);

    protected override IReadOnlyList<ShapeLook> Fills => [axis.Axis.TitleLook];

    protected override void Remove() => axis.Axis.Title = null;

    public override VbaType Type => Described;
}

/// <summary>DisplayUnitLabel: what an axis says of the unit its numbers are in.</summary>
sealed class DisplayUnitObject(AxisObject axis) : ChartWords(axis.Holder)
{
    internal override (int Element, int First, int Second)? Picked => axis.Told(30);

    public static readonly VbaType Described = VbaType.Of<DisplayUnitObject>("DisplayUnitLabel", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Inherits(Shared);
    });

    public override VbaObject? Parent => axis;

    protected override string Named => In("Display Units Label", "Beschriftung der Anzeigeeinheiten");

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    protected override string Text
    {
        get => axis.Axis.DisplayUnitWords ?? (axis.Axis.DisplayUnit is { } unit ? AxisObject.UnitWords(Book, unit) : "");
        set => axis.Axis.DisplayUnitWords = value;
    }

    protected override string? Formula { get => null; set => throw ExcelErrors.CannotSet("Formula", "DisplayUnitLabel"); }

    protected override bool Bold => true;

    protected override ChartText Letters => axis.Axis.DisplayUnitText;

    protected override ChartPart? Drawn => Laid(ChartPartKind.UnitLabel, axis.Axis);

    protected override IReadOnlyList<ShapeLook> Fills => [axis.Axis.DisplayUnitLook];

    protected override void Remove() => axis.Axis.DisplayUnitLabel = false;

    public override VbaType Type => Described;
}

/// <summary>Legend: what tells the series of a chart apart.</summary>
sealed class LegendObject(ChartObject chart) : ChartPiece(chart)
{
    internal override (int Element, int First, int Second)? Picked => (24, 0, 0);

    public static readonly VbaType Described = VbaType.Of<LegendObject>("Legend", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        t.Property("Position As XlLegendPosition", o => o.Chart.LegendPlace != null ? -4161 : ChartChoices.LegendPlaces.Of(o.Chart.Legend ?? throw ExcelErrors.Failed()), (o, value) =>
        {
            var place = ChartChoices.LegendPlaces.TryGet(value, out var known) ? known : throw DrawingErrors.Failed();
            o.Chart.LegendPlace = null;
            o.Chart.Legend = place;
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

    protected override string Named => In("Legend", "Legende");

    protected override AutomaticLook Automatic => new(LookPart.MixedChoice, null);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.LegendLook];

    protected override IReadOnlyList<DrawingText> Texts => [Chart.LegendText.TextIn(Book, 10)];

    protected override void Remove() => Chart.Legend = null;

    /// <summary>Whether the legend tells slices apart, not series.</summary>
    internal static bool AreSlices(Chart chart) => chart.Groups is [{ VariesColors: true }, ..] && chart.Series is [{ Kind: >= ChartKind.Pie and <= ChartKind.DoughnutExploded }, ..];

    /// <summary>The entries as they stand one below another or in a row.</summary>
    internal List<ChartPart> Entries => [.. Chart.Layout.Parts.Where(p => p.Kind == ChartPartKind.LegendEntry).OrderBy(p => p.Index)];

    /// <summary>Its place as the chart is drawn, in points.</summary>
    (double Left, double Top, double Width, double Height) Box => Laid(ChartPartKind.Legend) is { } drawn ? (drawn.Left - Inset, drawn.Top - Inset, drawn.Width, drawn.Height) : (0, 0, 0, 0);

    /// <summary>The height of a line of its letters.</summary>
    double Line => LineOf(Chart.LegendText.FontSize ?? Chart.Text.FontSize ?? (Chart.IsPlain ? 10 : 9));

    /// <summary>
    /// Where an entry stands and where its key, which is a square of 0.45 lines or a line 12 points long, with half its size before it and behind it. Entries are told as wide as the widest,
    /// in a legend at the side as wide as this (measured with letters of 8 to 24 points).
    /// </summary>
    internal ((double Left, double Top, double Width, double Height) Entry, (double Left, double Top, double Width, double Height) Key) PlaceOf(ChartPart entry)
    {
        var (box, line) = (Box, Line);
        // One there is no room for has a key as the last that is drawn.
        if ((Chart.Layout.Find(ChartPartKind.LegendKey, -1, entry.Index) ?? Chart.Layout.Parts.LastOrDefault(p => p.Kind == ChartPartKind.LegendKey)) is not { } drawn || entry.Told is not { } words)
            return default;
        var isLine = drawn.Width > 0.6 * line;
        var (wide, top) = (isLine ? 12 : 0.45 * line, (words.Top + words.Bottom) / 2 - Inset - 0.495 * line);
        var left = drawn.Left - Inset + (isLine ? 2.77 : -0.05 * line);
        var across = Chart.Legend is LegendPosition.Bottom or LegendPosition.Top;
        return (across ? (left - wide / 2, top, 2 * wide + Entries.Max(e => e.Told is { } own ? own.Right - own.Left : 0), line) : (box.Left + 1.5, top, box.Width - 3, line),
            (left, top + 0.225 * line, wide, 0.45 * line));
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
        t.Collection<LegendEntriesObject>("LegendEntry", o => o.Holder.Entries.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    LegendObject Holder => legend;

    /// <summary>An entry by its place as the legend shows them: from the top, where a stack has its last series first (measured).</summary>
    VbaValue Find(VbaValue index)
    {
        var all = legend.Entries;
        var place = ArgumentReading.Place(index, all.Count) is >= 0 and var found ? found : throw DrawingErrors.Failed();
        var part = all[place];
        // A file counts the series first, behind them the trend lines; slices and the bands of a surface by themselves.
        return new LegendEntryObject(legend, part.Point >= 0 ? part.Point : part.Trend >= 0 ? legend.Chart.Series.Count + part.Trend : part.SeriesIndex >= 0 ? part.SeriesIndex : part.Index, part);
    }

    public static VbaValue Of(LegendObject legend, VbaArguments a) => new LegendEntriesObject(legend) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => legend;

    public override VbaType Type => Described;
}

/// <summary>LegendEntry: a line of a legend, by its place among all the legend could show and by what of the drawn chart it is.</summary>
sealed class LegendEntryObject(LegendObject legend, int entry, ChartPart shown) : ChartPiece(legend.Holder)
{
    internal override (int Element, int First, int Second)? Picked => (12, Place + 1, 0);

    public static readonly VbaType Described = VbaType.Of<LegendEntryObject>("LegendEntry", t =>
    {
        DescribePiece(t, Has.Font | Has.Delete);
        t.Get("Index As Long", o => o.Place + 1);
        t.Get("LegendKey As LegendKey", o => new LegendKeyObject(o));
        t.Get("Left As Double", o => o.Box.Left);
        t.Get("Top As Double", o => o.Box.Top);
        t.Get("Width As Double", o => o.Box.Width);
        t.Get("Height As Double", o => o.Box.Height);
        t.Inherits(Shared);
    });

    (double Left, double Top, double Width, double Height) Box => legend.PlaceOf(shown).Entry;

    /// <summary>The place of its key.</summary>
    internal (double Left, double Top, double Width, double Height) Key => legend.PlaceOf(shown).Key;

    int Place => shown.Index;

    public int Entry => entry;

    public override VbaObject? Parent => legend;

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.LegendLook];

    protected override IReadOnlyList<DrawingText> Texts => [Chart.LegendEntryText(entry).TextIn(Book, 10)];

    protected override void Remove() => Chart.HiddenLegendEntries = [.. Chart.HiddenLegendEntries, entry];

    public override VbaType Type => Described;
}

/// <summary>LegendKey: the sign of a series in the legend, which looks as the series does.</summary>
sealed class LegendKeyObject(LegendEntryObject entry) : ChartPiece(entry.Holder)
{
    internal override (int Element, int First, int Second)? Picked => entry.Picked is var (_, first, second) ? (13, first, second) : null;

    public static readonly VbaType Described = VbaType.Of<LegendKeyObject>("LegendKey", t =>
    {
        DescribePiece(t, Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete);
        foreach (var name in new[] { "InvertIfNegative As Boolean", "MarkerBackgroundColor As Long", "MarkerBackgroundColorIndex As XlColorIndex", "MarkerForegroundColor As Long", "MarkerForegroundColorIndex As XlColorIndex",
            "MarkerSize As Long", "MarkerStyle As XlMarkerStyle", "Smooth As Boolean" })
        {
            var member = name.Split(' ')[0];
            t.Property(name, o => o.Told(member), (o, value) => o.Shown.Let(member, value));
        }
        SeriesObject.DescribePictures(t, o => o.Fills is [var look, ..] ? look : throw ExcelErrors.Failed());
        t.Get("Left As Double", o => o.Box.Left);
        t.Get("Top As Double", o => o.Box.Top);
        t.Get("Width As Double", o => o.Box.Width);
        t.Get("Height As Double", o => o.Box.Height);
        t.Inherits(Shared);
    });

    (double Left, double Top, double Width, double Height) Box => entry.Key;

    /// <summary>What the key stands for: a series, or a slice.</summary>
    ChartPiece Shown => LegendObject.AreSlices(Chart) ? new PointObject(new SeriesObject(Holder, Chart.Series[0]), entry.Entry)
        : Chart.Series is var all && entry.Entry < all.Count ? new SeriesObject(Holder, all[entry.Entry]) : throw ExcelErrors.Failed();

    VbaValue Told(string member) => Shown is PointObject && member is "Smooth" || ChartGroupObject.TypeOf(Chart.Kind) == -4103 && member is "Smooth" or "MarkerStyle" ? throw DrawingErrors.Failed() : Shown.Call(member);

    protected override AutomaticLook Automatic => Shown.Untold;

    public override VbaObject? Parent => entry;

    protected override IReadOnlyList<ShapeLook> Fills => LegendObject.AreSlices(Chart) ? [Chart.Series[0].Point(entry.Entry).Look] : Chart.Series is var all && entry.Entry < all.Count ? [all[entry.Entry].Look] : [];

    protected override void Remove() => Chart.HiddenLegendEntries = [.. Chart.HiddenLegendEntries, entry.Entry];

    public override VbaType Type => Described;
}
