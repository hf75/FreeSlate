using FreeSlate.Xlsx.Painting;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>
/// A chart on a sheet. It is changed in the file's own words: what this class does not know of a chart (of a later version,
/// of another program) stays as it is. The kinds Excel 2016 brought (<see cref="ChartKind.Waterfall"/> and those after it)
/// have fewer settings than the others: one a kind does not have reads as what it shows, and is refused.
/// </summary>
public sealed partial class Chart
{
    internal Chart(SheetDrawing drawing) => Drawing = drawing;

    /// <summary>The object on the sheet the chart is: its name, its place, its size.</summary>
    public SheetDrawing Drawing { get; private set; }

    public Worksheet Sheet => Drawing.Sheet;

    /// <summary>The part the chart stands in: asked of the drawing each time, as another kind may stand in one of another sort.</summary>
    internal string Part => Drawing.ChartPart ?? throw new InvalidOperationException("The chart was deleted.");

    internal XElement Root => Sheet.Workbook.Parts.Read(Part).Root!;

    /// <summary>Whether the chart is of one of the newer kinds, whose parts are written in words of their own.</summary>
    internal bool Extended => Root.Name.Namespace == ExtendedXml.Cx;

    XElement Body => Root.Element(Root.Name.Namespace + "chart") ?? throw new InvalidOperationException("The chart's part holds no chart.");

    internal XElement Plot => Body.Element(Body.Name.Namespace + "plotArea") ?? throw new InvalidOperationException("The chart has no plot area.");

    /// <summary>What holds the series of a chart of a newer kind.</summary>
    internal XElement? Region => Plot.Element(ExtendedXml.Cx + "plotAreaRegion");

    /// <summary>Changes the chart; the values it keeps of its cells are read anew where the references changed.</summary>
    internal void Change(Action change, bool values = false)
    {
        Sheet.Drawable();
        var part = Part;
        var document = Sheet.Workbook.Parts.Read(part);
        var look = Following();
        change();
        var extended = document.Root!.Name.Namespace == ExtendedXml.Cx;
        if (values && !extended)
            ChartCaches.Renew(document, Sheet);
        if (look != null)
            Follow(look);
        Sheet.Workbook.Parts.Write(part, document);
        // Names no chart refers to any more go.
        if (values && extended)
            ExtendedNames.Sweep(Sheet.Workbook);
    }

    /// <summary>Refuses a setting the newer kinds of charts do not have.</summary>
    internal void Classic(string setting)
    {
        if (Extended)
            throw new InvalidOperationException($"A chart of the kind {Kind} has no {setting}.");
    }

    /// <summary>Reads the values the chart keeps of its cells anew. Excel does so when it opens a workbook, other programs may not.</summary>
    public void Refresh() => Change(() => { }, true);

    /// <summary>
    /// The kind of the chart, <see cref="ChartKind.Other"/> for a combination of several. Another kind given to a chart is one
    /// for all its series: they keep their names, values, colors, labels and lines, the axes theirs where the kind has them.
    /// </summary>
    public ChartKind Kind
    {
        get
        {
            if (Extended)
                return ExtendedXml.KindOf(Region);
            var groups = Groups;
            if (groups.Count == 2 && groups[0].Kind == ChartKind.Column && ChartMarkup.IsStock(groups[1].Kind))
                return groups[1].Kind == ChartKind.StockOpenHighLowClose ? ChartKind.StockVolumeOpenHighLowClose : ChartKind.StockVolumeHighLowClose;
            // A second group of the same kind stands on the second axes.
            return groups.Count > 0 && groups.All(g => g.Kind == groups[0].Kind) ? groups[0].Kind : ChartKind.Other;
        }
        set
        {
            if (value is < ChartKind.Column or >= ChartKind.Other)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A chart is given a kind the list names.");
            if (value == Kind)
                return;
            var shown = PivotTable;
            if (shown != null)
                Pivot.ModelCharts.Check(value);
            if (Extended || ExtendedMarkup.Is(value))
                ExtendedCharts.Convert(this, value);
            else
                ChartKinds.Convert(this, value);
            Remember(value);
            // A chart that holds the values itself gets them anew.
            if (shown is { OnSheet: false })
                Pivot.SheetlessCharts.Follow(shown);
        }
    }

    /// <summary>
    /// Whether the chart has none of the looks new charts have since 2013, as those made before and those of Excel's older commands for macros: what is added to it has none either. Labels tell nothing of it, for
    /// those say in every chart that they have no effects.
    /// </summary>
    internal bool IsPlain => !Extended && !Root.Descendants().Any(e => e.Name == A + "effectLst" && !e.HasElements && e.Parent!.Name == C + "spPr" && e.Parent.Parent?.Name.LocalName is not ("dLbls" or "dLbl") || e.Name == A + "defRPr" && e.Attribute("kern") != null);

    /// <summary>A piece from its markup, with the looks new ones have in this chart.</summary>
    internal XElement Made(string markup)
    {
        var made = ChartHost.Sized(Sheet.Workbook.Host, ChartMarkup.Parse(markup));
        if (IsPlain)
            return ChartMarkup.Plainly(made);
        // Pieces of a chart with a style get its looks when the change is done.
        if (styling || HasLooks)
        {
            FreshLooks.Mark(made);
            added = true;
        }
        return made;
    }

    /// <summary>Makes a new chart plain, as Excel's older commands for macros begin them: without a title, the legend at the right.</summary>
    internal void Plain()
    {
        Change(() =>
        {
            ChartMarkup.Plainly(Root);
            Body.Elements(C + "title").Remove();
            // The name of an only series still stands above, as Excel's title of its own.
            Set(Body, "autoTitleDeleted", false, ChartXml.Body);
            Body.Elements(C + "legend").Remove();
            Put(Body, ChartMarkup.Plainly(ChartMarkup.Parse(ChartMarkup.Legend("r"))), ChartXml.Body);
        });
        LookPart.Give(Sheet.Workbook, Part, null, null);
    }

    /// <summary>The kind of a group of series; that of a group without any is the one the chart had last.</summary>
    /// <param name="series">The one of its series to tell the kind of; null for that of the group.</param>
    internal ChartKind KindOf(XElement group, XElement? series = null)
    {
        var said = ChartXml.KindOf(group, series, !Sheet.Workbook.Office2007);
        return !ChartSeries.In(group).Any() && Sheet.Workbook.EmptyCharts.TryGetValue(Part, out var known) && known.Said == said ? known.Kind : said;
    }

    /// <summary>Keeps the kind of a chart without series for those to come (<see cref="Workbook.EmptyCharts"/>).</summary>
    internal void Remember(ChartKind kind)
    {
        if (!Extended && Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName)).ToList() is [var group] && !ChartSeries.In(group).Any())
            Sheet.Workbook.EmptyCharts[Part] = (ChartXml.KindOf(group, !Sheet.Workbook.Office2007), kind);
    }

    /// <summary>The groups of series drawn alike: one for a plain chart, one for each kind and each pair of axes of a combination.</summary>
    public IReadOnlyList<ChartGroup> Groups => Region is { } region ? [new ChartGroup(this, region)] : [.. Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName)).Select(e => new ChartGroup(this, e))];

    /// <summary>The series in the order the chart shows them.</summary>
    public IReadOnlyList<ChartSeries> Series => Region is { } region ? [.. ExtendedXml.SeriesOf(region).Select(s => new ChartSeries(this, s))] : [.. ChartXml.Ordered(Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName))).Select(s => new ChartSeries(this, s))];

    /// <summary>Adds a series of the kind of the last one.</summary>
    /// <param name="values">The cells of the values: B2:B5, Data!B2:B5, a defined name.</param>
    /// <param name="name">A name, or the cell that holds it, with an equals sign: =B1.</param>
    /// <param name="categories">The cells of the categories, or of the x values of points.</param>
    /// <param name="sizes">The cells of the sizes of bubbles.</param>
    public ChartSeries AddSeries(string values, string? name = null, string? categories = null, string? sizes = null)
    {
        Free();
        var from = ChartSource.Line(Sheet, values);
        var labels = categories == null ? null : ChartSource.Absolute(Sheet, categories);
        var large = sizes == null ? null : ChartSource.Line(Sheet, sizes);
        var cell = name?.StartsWith('=') == true ? ChartSource.Line(Sheet, name) : null;
        Restore();
        if (Extended)
        {
            if (large != null)
                throw new InvalidOperationException("Only bubbles have sizes.");
            XElement? added = null;
            Change(() => added = ExtendedCharts.AddSeries(this, new SeriesSource(from, cell, labels), cell == null ? name : null), true);
            return new ChartSeries(this, added!);
        }
        var group = Plot.Elements().LastOrDefault(e => ChartXml.Groups.Contains(e.Name.LocalName)) ?? throw new InvalidOperationException("The chart has no plot area to add a series to.");
        var kind = KindOf(group);
        if (ChartMarkup.IsStock(kind) || kind == ChartKind.Other)
            throw new InvalidOperationException("This kind of chart takes no more series.");
        var all = AllSeries;
        if (all.Count >= ChartMarkup.MostSeries)
            throw new InvalidOperationException("The maximum number of data series per chart is 255.");
        var index = all.Select(s => s.Index).DefaultIfEmpty(-1).Max() + 1;
        var source = new SeriesSource(from, cell, labels, large, labels == null ? CategoryKind.Texts : ChartSource.KindOf(Sheet, labels));
        var made = Made(ChartMarkup.Series(kind, source, index, ChartSource.Of(Sheet, [source]).Points));
        Change(() =>
        {
            Set(made, "order", (all.Select(s => (int)(Number(s.Element, "order") ?? 0)).DefaultIfEmpty(-1).Max() + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), ChartXml.Series);
            if (name != null && cell == null)
                Put(made, new XElement(C + "tx", new XElement(C + "v", name)), ChartXml.Series);
            // The line points added later do not show is a wider one than that of those a chart is made with (measured).
            if (kind == ChartKind.Scatter)
                made.Element(C + "spPr")?.Element(A + "ln")?.SetAttributeValue("w", "25400");
            if (group.Elements(C + "ser").LastOrDefault() is { } last)
                last.AddAfterSelf(made);
            else
                Put(group, made, Group);
        }, true);
        return new ChartSeries(this, made);
    }

    /// <summary>A chart of a newer kind that lost its last series does not say its kind any more: it begins anew as one of columns.</summary>
    void Restore()
    {
        if (Extended && Series.Count == 0)
            ExtendedCharts.Exchange(this, ChartKind.Column, ChartMarkup.Chart(ChartKind.Column, ChartSource.Of(Sheet, [])));
    }

    /// <summary>
    /// Gives the chart other cells to show, as Excel's dialog for choosing data does: the series it has keep their looks,
    /// more are added in the kind of the last, those left over go.
    /// </summary>
    /// <param name="data">The cells with the names of their rows and columns (see <see cref="Worksheet.AddChart(ChartKind, string, string, bool?)"/>).</param>
    public void SetData(string data, bool? seriesInRows = null)
    {
        if (!Extended && Pivot.PivotCharts.At(Sheet, data) is { } table)
        {
            Pivot.PivotCharts.Show(this, table);
            return;
        }
        Free();
        // Read before anything changes, too: cells that are refused leave the chart its filters.
        _ = Read();
        Restore();
        foreach (var hidden in AllSeries.Where(s => s.Filtered).ToList())
            hidden.Filtered = false;
        var series = Series;
        var (kind, source) = Read();
        if (Extended)
        {
            Change(() => ExtendedCharts.SetData(this, source), true);
            return;
        }
        Change(() =>
        {
            for (var i = 0; i < source.Series.Count; i++)
            {
                var from = source.Series[i];
                if (i < series.Count)
                {
                    series[i].Take(from);
                    continue;
                }
                var index = AllSeries.Select(s => s.Index).DefaultIfEmpty(-1).Max() + 1;
                var made = Made(ChartMarkup.Series(kind, from, index, source.Points));
                var group = Plot.Elements().Last(e => ChartXml.Groups.Contains(e.Name.LocalName));
                if (group.Elements(C + "ser").LastOrDefault() is { } last)
                    last.AddAfterSelf(made);
                else
                    Put(group, made, Group);
            }
            for (var i = source.Series.Count; i < series.Count; i++)
                ChartKinds.Remove(this, series[i].Element);
        }, true);

        (ChartKind, ChartSource) Read()
        {
            var shown = Series;
            var like = shown.Count == 0 && (Extended || Kind is ChartKind.Other) ? ChartKind.Column : Kind is ChartKind.Other ? shown[^1].Kind : Kind;
            var read = ChartSource.Read(Sheet, data, like, seriesInRows);
            ChartMarkup.Check(like, read.Series.Count);
            return (like, read);
        }
    }

    internal static string? TitleOf(XElement parent)
    {
        if (parent.Element(C + "title")?.Element(C + "tx") is not { } text)
            return null;
        return text.Element(C + "rich") is { } rich
            ? string.Join("\n", rich.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? ""))))
            : text.Descendants(C + "v").FirstOrDefault()?.Value;
    }

    internal static string? TitleFormulaOf(XElement parent) => parent.Element(C + "title")?.Element(C + "tx")?.Element(C + "strRef")?.Element(C + "f")?.Value is { } formula ? "=" + formula : null;

    /// <summary>Gives a chart or an axis a title: a text, a cell's, or none; one it has keeps its look.</summary>
    internal static void SetTitle(XElement parent, string? text, string? formula, string[] order, Func<XElement> make)
    {
        if (text == null && formula == null)
        {
            parent.Elements(C + "title").Remove();
            return;
        }
        if (parent.Element(C + "title") is not { } title)
        {
            title = make();
            Put(parent, title, order);
        }
        if (formula != null)
        {
            Put(title, new XElement(C + "tx", new XElement(C + "strRef", new XElement(C + "f", formula))), ChartXml.Title);
            return;
        }
        Put(title, TextFor(title, text!), ChartXml.Title);
    }

    /// <summary>A text for a piece, line by line (c:tx): its letters look as those of the text the piece had, or as the look it has for texts to come.</summary>
    internal static XElement TextFor(XElement piece, string text)
    {
        var had = piece.Element(C + "tx")?.Element(C + "rich");
        var body = had?.Element(A + "bodyPr") ?? piece.Element(C + "txPr")?.Element(A + "bodyPr") ?? new XElement(A + "bodyPr");
        var look = had != null ? had.Element(A + "p")?.Element(A + "pPr") : UsualLetters(piece);
        var letters = had?.Descendants(A + "rPr").FirstOrDefault() ?? new XElement(A + "rPr", new XAttribute("lang", "en-US"));
        var rich = new XElement(C + "rich", new XElement(body), new XElement(A + "lstStyle"));
        foreach (var line in text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n', '\r'))
            rich.Add(new XElement(A + "p", look == null ? null : new XElement(look), line.Length > 0 ? new XElement(A + "r", new XElement(letters), new XElement(A + "t", line)) : null));
        return new XElement(C + "tx", rich);
    }

    /// <summary>The words somebody put at a piece in place of those it says itself; null for these.</summary>
    internal static string? WordsOf(XElement piece) => piece.Element(C + "tx")?.Element(C + "rich") is { } rich
        ? string.Join("\n", rich.Elements(A + "p").Select(p => string.Concat(p.Descendants(A + "t").Select(t => t.Value)))) : null;

    /// <summary>Puts words at such a piece, or takes them away.</summary>
    internal static void SetWords(XElement piece, string? words, string[] order)
    {
        if (words != null)
            Put(piece, TextFor(piece, words), order);
        else
            piece.Elements(C + "tx").Remove();
    }

    /// <summary>
    /// How the letters of a text written into a piece begin: as the piece says of its texts to come. One that says nothing has to
    /// say so with an empty look: without any, the letters are those of any drawing, Arial in 18 pt, not the piece's own.
    /// </summary>
    internal static XElement UsualLetters(XElement piece) =>
        piece.Element(C + "txPr")?.Element(A + "p")?.Element(A + "pPr") ?? new XElement(A + "pPr", new XElement(A + "defRPr"));

    /// <summary>The series whose name a chart has for its title by itself: the only one, or the first of a pie of several, which shows none of the others (measured); null where nothing does.</summary>
    internal ChartSeries? Namer => Series switch
    {
        [var only] => only,
        [var first, ..] when !Extended && Groups.Count == 1 && first.Kind is >= ChartKind.Pie and < ChartKind.Doughnut => first,
        _ => null,
    };

    /// <summary>
    /// The text of the title, its lines apart by line breaks; null for a chart without one. A new chart of one series
    /// shows that one's name for its title.
    /// </summary>
    public string? Title
    {
        get
        {
            if (Extended)
                return ExtendedXml.TextOf(Body.Element(ExtendedXml.Cx + "title"));
            if (Body.Element(C + "title") is not { } title)
                return null;
            return title.Element(C + "tx") != null ? TitleOf(Body) : Namer?.Name;
        }
        set => Change(() =>
        {
            if (Extended)
            {
                ExtendedCharts.SetTitle(this, Body, value, null, ExtendedXml.Body, ExtendedMarkup.Title);
                return;
            }
            SetTitle(Body, value, null, ChartXml.Body, NewTitle);
            Set(Body, "autoTitleDeleted", value == null, ChartXml.Body);
        }, Extended);
    }

    /// <summary>The cell the title shows: =Sheet1!$A$1; null for a text of its own.</summary>
    public string? TitleFormula
    {
        get => Extended ? ExtendedCharts.FormulaOf(this, Body.Element(ExtendedXml.Cx + "title")) : TitleFormulaOf(Body);
        set
        {
            var formula = value == null ? null : ChartSource.Absolute(Sheet, value);
            Change(() =>
            {
                if (Extended)
                {
                    ExtendedCharts.SetTitle(this, Body, null, formula, ExtendedXml.Body, ExtendedMarkup.Title);
                    return;
                }
                SetTitle(Body, null, formula, ChartXml.Body, NewTitle);
                Set(Body, "autoTitleDeleted", formula == null, ChartXml.Body);
            }, true);
        }
    }

    /// <summary>A title made anew. Where the chart says how large its letters are, those are a fifth larger, whatever its style says (measured).</summary>
    internal XElement NewTitle()
    {
        var title = Made(ChartMarkup.Title());
        if (Text.FontSize is { } size)
        {
            foreach (var letters in title.Descendants(A + "defRPr").Where(e => e.Attribute("sz") != null))
                letters.SetAttributeValue("sz", ((long)Math.Round(size * 120)).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        return title;
    }

    XElement TitleElement => Body.Element(Body.Name.Namespace + "title") ?? throw new InvalidOperationException("The chart has no title.");

    /// <summary>The order the pieces of a title or of a legend stand in.</summary>
    string[] TitleOrder => Extended ? ExtendedXml.Title : ChartXml.Title;

    /// <summary>Whether the chart has a title, be it one Excel makes.</summary>
    internal bool HasTitle => Body.Element(Body.Name.Namespace + "title") != null;

    /// <summary>The title to read from; of one Excel makes up, which the file has no piece of, an empty one.</summary>
    XElement TitleToRead() => !HasTitle && ShowsTitle ? new XElement(C + "title") : TitleElement;

    /// <summary>Changes the title. One Excel makes up gets its piece of the file then, and keeps showing the name of the series.</summary>
    void ChangeTitle(Action change) => Change(() =>
    {
        if (!HasTitle && ShowsTitle)
            Put(Body, new XElement(C + "title", new XElement(C + "overlay", new XAttribute("val", "0"))), ChartXml.Body);
        change();
    });

    /// <summary>Whether the title lies over the plot area, not above it.</summary>
    public bool TitleOverlay
    {
        get => Extended ? SheetSections.Flag(Body.Element(ExtendedXml.Cx + "title"), "overlay", false) : Says(Body.Element(C + "title"), "overlay");
        set => ChangeTitle(() =>
        {
            if (Extended)
                TitleElement.SetAttributeValue("overlay", value ? "1" : "0");
            else
                Set(TitleElement, "overlay", value, ChartXml.Title);
        });
    }

    /// <summary>How the letters of the title look.</summary>
    public ChartText TitleText => new(TitleToRead, ChangeTitle, TitleOrder) { Culture = Sheet.Workbook.Culture };

    public ShapeLook TitleLook => new(TitleToRead, "spPr", ChangeTitle, 9525, TitleOrder) { Home = Home };

    /// <summary>Where the legend stands; null for a chart without one.</summary>
    public LegendPosition? Legend
    {
        get => Extended ? ExtendedCharts.Legend(Body) : Body.Element(C + "legend") is not { } legend ? null
            : Val(legend, "legendPos") switch { "b" => LegendPosition.Bottom, "t" => LegendPosition.Top, "l" => LegendPosition.Left, "tr" => LegendPosition.TopRight, _ => LegendPosition.Right };
        set => Change(() =>
        {
            if (Extended)
            {
                ExtendedCharts.SetLegend(Body, value);
                return;
            }
            if (value is not { } position)
            {
                Body.Elements(C + "legend").Remove();
                return;
            }
            var place = position switch { LegendPosition.Bottom => "b", LegendPosition.Top => "t", LegendPosition.Left => "l", LegendPosition.TopRight => "tr", _ => "r" };
            if (Body.Element(C + "legend") is { } legend)
            {
                // One moved by hand goes where it is told to.
                legend.Elements(C + "layout").Remove();
                Set(legend, "legendPos", place, ChartXml.Legend);
            }
            else
                Put(Body, Made(ChartMarkup.Legend(place)), ChartXml.Body);
        });
    }

    XElement LegendElement => Body.Element(Body.Name.Namespace + "legend") ?? throw new InvalidOperationException("The chart has no legend.");

    string[] LegendOrder => Extended ? ExtendedXml.Title : ChartXml.Legend;

    /// <summary>Whether the legend lies over the plot area, not beside it.</summary>
    public bool LegendOverlay
    {
        get => Extended ? SheetSections.Flag(Body.Element(ExtendedXml.Cx + "legend"), "overlay", false) : Says(Body.Element(C + "legend"), "overlay");
        set => Change(() =>
        {
            if (Extended)
                LegendElement.SetAttributeValue("overlay", value ? "1" : "0");
            else
                Set(LegendElement, "overlay", value, ChartXml.Legend);
        });
    }

    public ChartText LegendText => new(() => LegendElement, c => Change(c), LegendOrder);

    public ShapeLook LegendLook => new(() => LegendElement, "spPr", c => Change(c), 9525, LegendOrder) { Home = Home };

    /// <summary>What the chart draws for empty cells.</summary>
    public EmptyCells EmptyCells
    {
        get => Extended ? EmptyCells.Gap : Val(Body, "dispBlanksAs") switch { "gap" => EmptyCells.Gap, "span" => EmptyCells.Connect, _ => EmptyCells.Zero };
        set => Change("choice of what empty cells show", () => Set(Body, "dispBlanksAs", value switch { EmptyCells.Gap => "gap", EmptyCells.Connect => "span", _ => "zero" }, ChartXml.Body));
    }

    /// <summary>Whether the chart shows the cells of hidden rows and columns too.</summary>
    public bool ShowsHiddenCells { get => !Extended && !Flag(Body, "plotVisOnly", true); set => Change("choice of showing hidden cells", () => Set(Body, "plotVisOnly", !value, ChartXml.Body), true); }

    /// <summary>The fill and the line of the whole chart, and those of the area the series are drawn in.</summary>
    public ShapeLook Look => new(() => Root, "spPr", c => Change(c), 9525, Extended ? ExtendedXml.Space : Space) { Home = Home };

    public ShapeLook PlotLook => Extended
        ? new(() => Region!.Element(ExtendedXml.Cx + "plotSurface") ?? new XElement(ExtendedXml.Cx + "plotSurface"), "spPr", c => Change(() =>
        {
            SheetSections.Child(Region!, "plotSurface", ExtendedXml.Region);
            c();
        }), 9525, ["spPr", "extLst"]) { Home = Home }
        : new(() => Plot, "spPr", c => Change(c), 9525, PlotOrder) { Home = Home };

    /// <summary>How the letters of the chart look: set, they are those of all its pieces; the title's are a fifth larger.</summary>
    public ChartText Text => new(() => Root, c => Change(c), Extended ? ExtendedXml.Space : Space) { Pieces = Lettered, Culture = Sheet.Workbook.Culture };

    /// <summary>
    /// The pieces with letters. Those of the newer kinds have to say them each (measured: what the chart says of its letters
    /// alone changes none in Excel).
    /// </summary>
    IEnumerable<(XElement, double)> Lettered() => Body.Descendants().Where(e => Extended
            ? e.Name.Namespace == ExtendedXml.Cx && (e.Name.LocalName is "title" or "legend" or "dataLabels" or "unitsLabel" || e.Name.LocalName == "axis" && e.Element(ExtendedXml.Cx + "tickLabels") != null || e.Element(ExtendedXml.Cx + "txPr") != null)
            : e.Name.Namespace == C && (e.Element(C + "txPr") ?? e.Element(C + "tx")?.Element(C + "rich")) != null)
        .Select(e => (e, e.Name.LocalName == "title" && e.Parent == Body ? 1.2 : 1));

    /// <summary>Whether the corners of the chart are rounded.</summary>
    public bool RoundedCorners { get => !Extended && Says(Root, "roundedCorners"); set => Change("rounded corners", () => Set(Root, "roundedCorners", value, Space)); }

    /// <summary>
    /// Whether a switch of the chart is on: what its element says. One the file leaves out is on, as the schema has it, unless Excel 2007 wrote the file
    /// (measured: xlsx/print/c-leftout, c-leftout07).
    /// </summary>
    internal bool Says(XElement? parent, string name) => parent != null && Pptx.Charts.ChartModel.Says(parent, name, Sheet.Workbook.Office2007, null);

    /// <summary>Changes a setting the newer kinds of charts do not have.</summary>
    void Change(string setting, Action change, bool values = false)
    {
        Classic(setting);
        Change(change, values);
    }

    internal XElement? AxisElement(bool values, bool second)
    {
        if (Extended)
            return Plot.Elements(ExtendedXml.Cx + "axis").Where(a => (a.Element(ExtendedXml.Cx + "valScaling") != null) == values).Skip(second ? 1 : 0).FirstOrDefault();
        var groups = Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName) && e.Element(C + "axId") != null).ToList();
        if (groups.Count == 0)
            return null;
        var ids = ChartKinds.PairsOf(this) is [var first, var other, ..] ? second ? other : first
            : groups.Find(g => ChartKinds.OnSecondAxis(this, g) == second)?.Elements(C + "axId").Select(e => (string?)e.Attribute("val") ?? "").ToList();
        return ids == null || ids.Count < 2 ? null : Plot.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Ax", StringComparison.Ordinal) && Val(e, "axId") == ids[values ? 1 : 0]);
    }

    ChartAxis? AxisOf(XElement? element) => element == null ? null : new ChartAxis(this, element);

    /// <summary>The axis of the categories, or of the x values of points; null for a chart without axes, as a pie.</summary>
    public ChartAxis? CategoryAxis => AxisOf(AxisElement(false, false));

    public ChartAxis? ValueAxis => AxisOf(AxisElement(true, false));

    /// <summary>The second axis of the categories, hidden as a rule; null where no series stands on the second axes.</summary>
    public ChartAxis? SecondCategoryAxis => AxisOf(AxisElement(false, true));

    public ChartAxis? SecondValueAxis => AxisOf(AxisElement(true, true));

    /// <summary>The axis of the series in depth, which some charts in three dimensions have.</summary>
    public ChartAxis? SeriesAxis => AxisOf(Plot.Element(C + "serAx"));

    /// <summary>How a chart in three dimensions is turned, in degrees: up and down (-90 to 90), and around (0 to 360).</summary>
    public (int Elevation, int Around) View
    {
        get => Extended ? default : ((int)(Number(Body.Element(C + "view3D"), "rotX") ?? 15), (int)(Number(Body.Element(C + "view3D"), "rotY") ?? 20));
        set
        {
            if (Body.Element(C + "view3D") is not { } view)
                throw new InvalidOperationException("Only a chart in three dimensions can be turned.");
            if (value.Elevation is < -90 or > 90 || value.Around is < 0 or > 360)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A chart is turned up by -90 to 90 degrees and around by 0 to 360.");
            string[] order = ["rotX", "hPercent", "rotY", "depthPercent", "rAngAx", "perspective", "extLst"];
            Change(() =>
            {
                Set(view, "rotX", ChartXml.Text(value.Elevation), order);
                Set(view, "rotY", ChartXml.Text(value.Around), order);
            });
        }
    }

    public override string ToString() => $"{Kind} {Drawing.Name}, {Series.Count} series";
}

/// <summary>The series of a chart drawn alike on the same axes, and what is said of them all.</summary>
public sealed partial class ChartGroup
{
    readonly Chart chart;
    readonly XElement element;

    internal ChartGroup(Chart chart, XElement element)
    {
        this.chart = chart;
        this.element = element;
    }

    public ChartKind Kind => Extended ? chart.Kind : chart.KindOf(element);

    public IReadOnlyList<ChartSeries> Series => Extended ? chart.Series : [.. element.Elements(C + "ser").Select(s => new ChartSeries(chart, s))];

    public bool OnSecondAxis => !Extended && ChartKinds.OnSecondAxis(chart, element);

    internal bool StandsOn(string axis) => !Extended && element.Elements(C + "axId").Any(a => (string?)a.Attribute("val") == axis);

    int? Whole(string name) => (int?)Number(element, name);

    void Change(string name, int? value, int least, int most, params string[] kinds)
    {
        if (!kinds.Contains(element.Name.LocalName))
            throw new InvalidOperationException($"A chart of the kind {Kind} has no such setting.");
        if (value < least || value > most)
            throw new ArgumentOutOfRangeException(nameof(value), value, $"The setting lies between {least} and {most}.");
        chart.Change(() => Set(element, name, value?.ToString(System.Globalization.CultureInfo.InvariantCulture), Group));
    }

    /// <summary>The room between the columns of two categories, in percent of a column's width: 0 to 500; of lines that between their bars (<see cref="UpDownBars"/>).</summary>
    public int? GapWidth
    {
        get => Extended ? ExtendedGap : (int?)Number(element.Element(C + "upDownBars") ?? element, "gapWidth");
        set
        {
            if (Extended)
                ExtendedGap = value;
            else if (element.Element(C + "upDownBars") is { } bars)
                chart.Change(() => Set(bars, "gapWidth", (value is < 0 or > 500 ? throw new ArgumentOutOfRangeException(nameof(value), value, "The setting lies between 0 and 500.") : value ?? 150).ToString(System.Globalization.CultureInfo.InvariantCulture), ["gapWidth", "upBars", "downBars"]));
            else
                Change("gapWidth", value, 0, 500, "barChart", "bar3DChart", "ofPieChart");
        }
    }

    /// <summary>How far the columns of one category lie over one another, in percent: -100 (apart) to 100 (one over the other).</summary>
    public int? Overlap { get => Whole("overlap"); set => Change("overlap", value, -100, 100, "barChart"); }

    /// <summary>Where the first slice of a pie begins, in degrees clockwise from the top.</summary>
    public int? FirstSliceAngle { get => Whole("firstSliceAng"); set => Change("firstSliceAng", value, 0, 360, "pieChart", "doughnutChart"); }

    /// <summary>The size of a doughnut's hole in percent of the whole: 1 to 90.</summary>
    public int? HoleSize { get => Whole("holeSize"); set => Change("holeSize", value, 1, 90, "doughnutChart"); }

    /// <summary>The size of the bubbles in percent of what Excel makes them: 0 to 300.</summary>
    public int? BubbleScale { get => Whole("bubbleScale"); set => Change("bubbleScale", value, 0, 300, "bubbleChart"); }

    /// <summary>Whether each point of a single series has a color of its own.</summary>
    public bool VariesColors
    {
        get => Extended ? Kind is ChartKind.Treemap or ChartKind.Sunburst : element.Name.LocalName != "stockChart" && chart.Says(element, "varyColors");
        set
        {
            if (value == VariesColors)
                return;
            chart.Classic("choice of varied colors");
            chart.Change(() =>
            {
                Set(element, "varyColors", value, Group);
                if (element.Elements(C + "ser").ToList() is [var only])
                    ChartKinds.Vary(chart, only, Kind, value);
            });
        }
    }
}
