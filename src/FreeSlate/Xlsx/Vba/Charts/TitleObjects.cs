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

    /// <summary>Whether they are bold then, as those of titles are.</summary>
    protected virtual bool Bold => false;

    protected override IReadOnlyList<DrawingText> Texts => [Letters.TextIn(Book, Size, () => Text = Text, Bold)];

    /// <summary>How large the text is with the room around it (measured: "Sold" in bold letters of 18 points is 39 by 25).</summary>
    protected virtual (double Width, double Height) Extent
    {
        get
        {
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
    public static readonly VbaType Described = VbaType.Of<ChartTitleObject>("ChartTitle", t =>
    {
        DescribePiece(t, Has.Look | Has.Font | Has.Shadow | Has.Delete | Has.Properties);
        DescribeWords(t);
        DescribeSize(t);
        t.Property("IncludeInLayout As Boolean", o => !o.Chart.TitleOverlay, (o, value) => o.Chart.TitleOverlay = !value.ToBoolean());
        t.Inherits(Shared);
    });

    protected override string Named => In("Title", "Titel");

    protected override AutomaticLook Automatic => new(null, null);

    /// <summary>The words: of a cell what it says now, of a chart without a title the name of its only series, which it would have for one. No words are no title (measured).</summary>
    protected override string Text
    {
        get => Chart.TitleFormula is { } cell ? ChartReferences.WordsOf(Sheet, cell) ?? Chart.TitleShown : !Chart.HasTitle && Chart.Series is [var only] ? new SeriesObject(Holder, only).Call("Name").ToText() : Chart.TitleShown;
        set => Chart.Title = value.Length > 0 ? value : null;
    }

    protected override string? Formula { get => Chart.TitleFormula; set => Chart.TitleFormula = value; }

    protected override ChartText Letters => Chart.TitleText;

    protected override double Size => 18;

    protected override bool Bold => true;

    protected override ChartPlace? Place { get => Chart.TitlePlace; set => Chart.TitlePlace = value; }

    protected override (double Left, double Top) Usual => (Math.Max(0, (Wide - Extent.Width) / 2 - Inset), Edge - Inset);

    /// <summary>Where the title ends that stands above, counted from the edge of the chart.</summary>
    internal double Bottom => Edge + Extent.Height;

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

    protected override string Named => In("Text Axis ", "Text Achse ") + axis.Number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    protected override AutomaticLook Automatic => new(null, null);

    protected override string Text { get => axis.Axis.TitleFormula is { } cell ? ChartReferences.WordsOf(Sheet, cell) ?? axis.Axis.Title ?? "" : axis.Axis.Title ?? ""; set => axis.Axis.Title = value.Length > 0 ? value : null; }

    protected override bool Bold => true;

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

    protected override string Named => In("Display Units Label", "Beschriftung der Anzeigeeinheiten");

    protected override AutomaticLook Automatic => new(null, null);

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

    protected override AutomaticLook Automatic => new(null, null);

    protected override IReadOnlyList<ShapeLook> Fills => [Chart.LegendLook];

    protected override IReadOnlyList<DrawingText> Texts => [Chart.LegendText.TextIn(Book, 10)];

    protected override void Remove() => Chart.Legend = null;

    /// <summary>What the legend shows: the names of the series, or of the points of a pie.</summary>
    internal static List<string> Entries(Chart chart)
    {
        var names = new List<string>();
        if (AreSlices(chart))
        {
            names.AddRange(SeriesValues.Of(chart.Sheet, chart.Series[0], SeriesPart.Categories).Select(v => v.ToText()));
            return names;
        }
        names.AddRange(chart.Series.Select(s => s.Name.Length > 0 ? s.Name : "Series 1"));
        foreach (var series in chart.Series)
            names.AddRange(series.Trendlines.Select(line => line.Name ?? TrendlineObject.NameOf(chart.Sheet.Workbook, line, series.Name)));
        return names;
    }

    /// <summary>Whether the legend tells slices apart, not series.</summary>
    internal static bool AreSlices(Chart chart) => chart.Groups is [{ VariesColors: true }, ..] && chart.Series is [{ Kind: >= ChartKind.Pie and <= ChartKind.DoughnutExploded }, ..];

    /// <summary>The widths of the entries with their keys, and the height of a line of them.</summary>
    (List<double> Widths, double Line) Letters()
    {
        var chart = Chart;
        var size = chart.LegendText.FontSize ?? chart.Text.FontSize ?? (chart.IsPlain ? 10 : 9);
        var letters = chart.LegendText.FamilyIn(Book);
        var hidden = chart.HiddenLegendEntries;
        var lines = !AreSlices(chart) && (chart.Series.Any(s => s.Kind is >= ChartKind.Line and <= ChartKind.Line3D or > ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers or ChartKind.Radar or ChartKind.RadarMarkers || s.Trendlines.Count > 0));
        var key = lines ? 24 : 0.9 * LineOf(size);
        return ([.. Entries(chart).Where((_, i) => !hidden.Contains(i)).Select(n => key + WidthOf(n, letters, size)).DefaultIfEmpty(key)], LineOf(size));
    }

    /// <summary>What stands between two lines of a legend.</summary>
    const double Padding = 5.85;

    /// <summary>The size of the legend, as it is drawn: the entries below one another at the side, else in rows (measured: vbaexcel3/12, Places).</summary>
    internal (double Width, double Height) Extent
    {
        get
        {
            var (widths, line) = Letters();
            if (Chart.Legend is not (LegendPosition.Bottom or LegendPosition.Top))
                return (Math.Min(widths.Max() + 6, Wide / 3 + 3), Math.Min(widths.Count, Math.Max(1, Math.Floor((High - Head - 2 * Edge) / (line + Padding)))) * (line + Padding));
            var room = Math.Max(1, Wide - 30);
            if (widths.Sum() <= room)
                return (Math.Min(1.2 * widths.Sum(), room), line + Padding);
            var rows = (int)Math.Ceiling(widths.Count / Math.Max(1, Math.Floor(room / widths.Max())));
            return (Math.Ceiling(widths.Count / (double)rows) * widths.Max(), rows * (line + Padding) - 1.5 * (rows - 1));
        }
    }

    /// <summary>What a title takes above.</summary>
    double Head => Chart.ShowsTitle && !Chart.TitleOverlay ? new ChartTitleObject(Holder).Bottom : 0;

    (double Left, double Top, double Width, double Height) Box
    {
        get
        {
            var (width, height) = Extent;
            if (Chart.LegendPlace is { } said)
                return InPoints(said, width, height);
            var middle = (Head + High - height) / 2 - Inset;
            return Chart.Legend switch
            {
                LegendPosition.Bottom => ((Wide - width) / 2 - Inset, High - height - Edge - Inset, width, height),
                LegendPosition.Top => ((Wide - width) / 2 - Inset, Head + Edge - Inset, width, height),
                LegendPosition.Left => (Edge - Inset, middle, width, height),
                LegendPosition.TopRight => (Wide - width - Edge - Inset, Head + Edge - Inset, width, height),
                _ => (Wide - width - Edge - Inset, middle, width, height),
            };
        }
    }

    /// <summary>Where an entry stands: each a line and what lies between two further down, or in a row beside the one before.</summary>
    internal (double Left, double Top, double Width, double Height) PlaceOf(int entry)
    {
        var (box, (widths, line)) = (Box, Letters());
        var width = widths.ElementAtOrDefault(entry);
        return Chart.Legend is LegendPosition.Bottom or LegendPosition.Top
            ? (box.Left + widths.Take(entry).Sum() + (box.Width - widths.Sum()) / (widths.Count + 1) * (entry + 1), box.Top + Padding / 2, width, line)
            : (box.Left + 1.5, box.Top + entry * (line + Padding) + Padding / 2, width, line);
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

    VbaValue Find(VbaValue index) => ArgumentReading.Place(index, Shown.Count) is >= 0 and var place ? new LegendEntryObject(legend, Shown[place], place) : throw DrawingErrors.Failed();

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
        t.Get("Left As Double", o => o.Box.Left);
        t.Get("Top As Double", o => o.Box.Top);
        t.Get("Width As Double", o => o.Box.Width);
        t.Get("Height As Double", o => o.Box.Height);
        t.Inherits(Shared);
    });

    /// <summary>Its place in a legend at the side, where the entries stand one below another; the size is that of its letters with the key.</summary>
    (double Left, double Top, double Width, double Height) Box => legend.PlaceOf(shown);

    int Place => shown;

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
    public static readonly VbaType Described = VbaType.Of<LegendKeyObject>("LegendKey", t =>
    {
        DescribePiece(t, Has.Border | Has.Interior | Has.Shadow | Has.ClearFormats | Has.Delete);
        foreach (var name in new[] { "InvertIfNegative As Boolean", "MarkerBackgroundColor As Long", "MarkerBackgroundColorIndex As XlColorIndex", "MarkerForegroundColor As Long", "MarkerForegroundColorIndex As XlColorIndex",
            "MarkerSize As Long", "MarkerStyle As XlMarkerStyle", "Smooth As Boolean" })
        {
            var member = name.Split(' ')[0];
            t.Property(name, o => o.Told(member), (o, value) => o.Shown.Let(member, value));
        }
        t.Refused("PictureType, PictureUnit, PictureUnit2", "is not done for the fills of charts");
        t.Refused("Left, Top, Width, Height", "are what Excel measures of the letters of a legend");
        t.Inherits(Shared);
    });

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
