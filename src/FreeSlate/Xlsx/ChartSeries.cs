using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

using static Charts.ChartXml;

/// <summary>A series of a chart: its cells, its kind, its look, and what is drawn beside it.</summary>
public sealed partial class ChartSeries
{
    readonly Chart chart;
    XElement element;

    internal ChartSeries(Chart chart, XElement element)
    {
        this.chart = chart;
        this.element = element;
        Index = Extended ? ExtendedXml.IndexOf(element) : (int)(Number(element, "idx") ?? 0);
    }

    /// <summary>Whether the series is one of a chart of a newer kind, which says things in other words.</summary>
    internal bool Extended => chart.Extended;

    /// <summary>The order the pieces of a series stand in.</summary>
    string[] Pieces => Extended ? ExtendedXml.Series : Series;

    /// <summary>The number of the series among all the chart has had: it gives the series its color of the theme.</summary>
    public int Index { get; }

    /// <summary>The series' element in the chart as it is now: found again by its number where it was made anew.</summary>
    internal XElement Element
    {
        get
        {
            var plot = chart.Plot;
            if (!element.Ancestors().Contains(plot))
                element = (Extended ? ExtendedXml.SeriesOf(chart.Region).FirstOrDefault(s => ExtendedXml.IndexOf(s) == Index) : plot.Elements().Where(e => Groups.Contains(e.Name.LocalName)).SelectMany(In).FirstOrDefault(s => Number(s, "idx") == Index)) ?? throw new InvalidOperationException("The series was taken out of its chart.");
            return element;
        }
    }

    /// <summary>The group the series stands in, or is filtered out of.</summary>
    internal XElement Group => Element.Name.Namespace == ChartExtensions.C15 ? Element.Ancestors().First(e => Groups.Contains(e.Name.LocalName)) : Element.Parent!;

    XElement? Data(params string[] names) => Element.Elements().FirstOrDefault(e => names.Contains(e.Name.LocalName));

    /// <summary>The cells of the values as the chart keeps them: Sheet1!$B$2:$B$5. Null for values the chart holds itself.</summary>
    public string? Values { get => Extended ? ExtendedCharts.ReferenceOf(chart, Element, false) : ChartCaches.FormulaOf(Data("val", "yVal")); set => Refer("val", "yVal", value ?? throw new ArgumentNullException(nameof(value)), false); }

    /// <summary>The cells of the categories, or of the x values of points; null for a series without.</summary>
    public string? Categories { get => Extended ? ExtendedCharts.ReferenceOf(chart, Element, true) : ChartCaches.FormulaOf(Data("cat", "xVal") ?? ChartCaches.AsideOf(Element, "cat")); set => Refer("cat", "xVal", value, true); }

    /// <summary>The cells of the sizes of bubbles.</summary>
    public string? Sizes { get => ChartCaches.FormulaOf(Data("bubbleSize")); set => Refer("bubbleSize", "bubbleSize", value, false); }

    void Refer(string plain, string points, string? reference, bool categories)
    {
        chart.Free();
        var formula = reference == null ? null : categories ? ChartSource.Absolute(chart.Sheet, reference) : ChartSource.Line(chart.Sheet, reference);
        if (Extended)
        {
            if (plain == "bubbleSize")
                throw new InvalidOperationException("Only bubbles have sizes.");
            chart.Change(() => ExtendedCharts.Refer(chart, Element, formula, categories), true);
            return;
        }
        var name = Group.Name.LocalName is "scatterChart" or "bubbleChart" ? points : plain;
        var source = new SeriesSource(formula ?? "", Categories: formula, Kind: categories && formula != null ? ChartSource.KindOf(chart.Sheet, formula) : CategoryKind.Numbers);
        chart.Change(() =>
        {
            if (categories)
                ChartCaches.Release(Element, "cat");
            if (formula == null)
                Element.Elements(C + name).Remove();
            else
                Put(Element, ChartMarkup.Parse(categories ? ChartMarkup.Categories(name, source) : ChartMarkup.Reference(name, formula, false)), Series);
        }, true);
    }

    /// <summary>The name of the series, which the legend shows: a text, or with an equals sign the cell to take it from (=B1).</summary>
    public string Name
    {
        get => NameReference is { } cell && !chart.OfTable && Painting.ChartValues.Shown(chart.Sheet, cell) is { } shown ? shown
            : Extended ? ExtendedXml.TextOf(Element) ?? "" : (Element.Element(C + "tx") ?? ChartCaches.AsideOf(Element, "tx"))?.Descendants(C + "v").FirstOrDefault()?.Value ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            chart.Free();
            var formula = value.StartsWith('=') ? ChartSource.Line(chart.Sheet, value) : null;
            if (Extended)
                chart.Change(() => ExtendedCharts.SetName(chart, Element, formula == null ? value : null, formula), true);
            else
            {
                chart.Change(() =>
                {
                    ChartCaches.Release(Element, "tx");
                    Put(Element, formula != null ? ChartMarkup.Parse(ChartMarkup.Reference("tx", formula, true)) : new XElement(C + "tx", new XElement(C + "v", value)), Series);
                }, true);
            }
        }
    }

    /// <summary>The cell the name comes from: =Sheet1!$B$1; null for a name of its own.</summary>
    public string? NameFormula => NameReference is { } formula ? "=" + formula : null;

    string? NameReference => Extended ? ExtendedNames.Resolve(chart.Sheet.Workbook, ExtendedXml.FormulaOf(Element)) : ChartCaches.FormulaOf(Element.Element(C + "tx") ?? ChartCaches.AsideOf(Element, "tx"));

    /// <summary>What the series is made of, to make it anew in another kind.</summary>
    internal SeriesSource Source => Extended ? ExtendedCharts.SourceOf(chart, Element, Index) with { Name = NameReference } : new(Values ?? "", NameReference, Categories, Sizes,
        Data("cat", "xVal")?.Elements().FirstOrDefault()?.Name.LocalName switch { "numRef" or "numLit" => CategoryKind.Numbers, "multiLvlStrRef" => CategoryKind.Levels, _ => CategoryKind.Texts }, Index);

    /// <summary>Takes other cells for the series, its look kept.</summary>
    internal void Take(SeriesSource from)
    {
        var points = Group.Name.LocalName is "scatterChart" or "bubbleChart";
        void Give(string name, string markup)
        {
            if (markup.Length == 0)
                Element.Elements(C + name).Remove();
            else
                Put(Element, ChartMarkup.Parse(markup), Series);
        }
        Give("tx", ChartMarkup.Reference("tx", from.Name, true));
        Give(points ? "xVal" : "cat", ChartMarkup.Categories(points ? "xVal" : "cat", from));
        Give(points ? "yVal" : "val", ChartMarkup.Reference(points ? "yVal" : "val", from.Values, false));
        if (from.Sizes != null)
            Give("bubbleSize", ChartMarkup.Reference("bubbleSize", from.Sizes, false));
    }

    /// <summary>
    /// The kind of the series. Columns, lines, areas and points can stand in one chart; a stacked kind takes the other series
    /// of its sort on the same axes with it. Where a series cannot stand with the others on its axes, as a pie with columns, it goes to the other ones.
    /// </summary>
    /// <exception cref="InvalidOperationException">A series of that kind can stand on neither axes beside the others.</exception>
    public ChartKind Kind
    {
        get => Extended ? chart.Kind : chart.KindOf(Group, Element);
        set
        {
            if (chart.PivotTable != null)
                Pivot.ModelCharts.Check(value);
            if (Filtered)
                Unfiltered(() => Kind = value);
            else if (!Extended && !ExtendedMarkup.Is(value))
                ChartKinds.Move(chart, this, value, OnSecondAxis);
            else if (Extended || chart.Series.Count == 1)
                chart.Kind = value;
            else
                throw new InvalidOperationException($"A series of the kind {value} cannot share a chart with others.");
        }
    }

    /// <summary>
    /// Whether the series stands on the second axes, the values' at the chart's far side. Where the last series of the first axes goes to the second, these become the first, as in Excel; an only series
    /// stays where it is.
    /// </summary>
    /// <exception cref="InvalidOperationException">The series cannot share those axes with what stands on them.</exception>
    public bool OnSecondAxis
    {
        get => !Extended && ChartKinds.OnSecondAxis(chart, Group);
        set
        {
            if (value)
                chart.Classic("second axes for a series");
            if (Filtered)
                Unfiltered(() => OnSecondAxis = value);
            else if (!Extended)
                ChartKinds.Move(chart, this, Kind, value);
        }
    }

    /// <summary>Changes a series that is filtered out as one that shows.</summary>
    void Unfiltered(Action change)
    {
        Filtered = false;
        try
        {
            change();
        }
        finally
        {
            Filtered = true;
        }
    }

    /// <summary>Whether the series is a line, whose color is its line's.</summary>
    internal bool Drawn => Group.Name.LocalName is "lineChart" or "scatterChart" or "stockChart" || Group.Name.LocalName == "radarChart" && Val(Group, "radarStyle") != "filled";

    /// <summary>The color one knows the series by: the fill of columns, areas and bubbles, the color of a line and its markers. Null for that of its place.</summary>
    public StyleColor? Color
    {
        get => Drawn ? Look.LineColor : Look.Fill;
        set
        {
            if (Extended)
            {
                Look.Fill = value;
                return;
            }
            var line = Drawn;
            ChangeLook(() =>
            {
                var fill = value is { } color ? ShapeColors.Fill(color) : chart.FillOf(Element, Index);
                void Paint(XElement? parent)
                {
                    if (parent?.Elements().FirstOrDefault(e => e.Name.LocalName is "solidFill" or "gradFill" or "pattFill") is { } had)
                        had.ReplaceWith(new XElement(fill));
                }
                if (line)
                {
                    // The line and its markers, those that are drawn.
                    foreach (var properties in new[] { Element.Element(C + "marker")?.Element(C + "spPr"), Element.Element(C + "spPr") })
                    {
                        Paint(properties);
                        Paint(properties?.Element(A + "ln"));
                    }
                    if (Element.Element(C + "spPr")?.Element(A + "ln")?.HasElements != true && Element.Element(C + "marker")?.Element(C + "spPr") == null)
                        Bare().LineColor = value;
                }
                else if (Element.Element(C + "spPr")?.Element(A + "solidFill") is { } solid)
                    solid.ReplaceWith(new XElement(fill));
                else if (value == null && Element.Element(C + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "gradFill" or "pattFill" or "blipFill" or "noFill") is { } other)
                    other.ReplaceWith(new XElement(fill));
                else
                    Bare().Fill = value ?? ShapeColors.Read(fill.Name.LocalName == "solidFill" ? fill : ChartMarkup.Parse(ChartMarkup.Accent(Index)));
            });
        }
    }

    /// <summary>Changes the looks of the series, and with them those of its points that have looks of their own: as Excel does, which has a point keep only what nobody says of all.</summary>
    void ChangeLook(Action change) => chart.Change(() =>
    {
        XElement? Copied(params string[] names) => names.Aggregate((XElement?)Element, (e, n) => e?.Element(C + n)) is { } looks ? new XElement(looks) : null;
        var (was, sign) = Extended ? (null, null) : (Copied("spPr"), Copied("marker"));
        change();
        if (!Extended)
            Dressing.Tell(Element, was, sign);
    });

    /// <summary>The look, changed as a part of a change under way.</summary>
    ShapeLook Bare() => new(() => Element, "spPr", change => change(), 28575, Series);

    /// <summary>The fill and the line of the series.</summary>
    public ShapeLook Look => new(() => Element, "spPr", ChangeLook, Extended ? 9525 : 28575, Pieces) { Home = chart.Home };

    /// <summary>The sign at the points of a line; none for a line without.</summary>
    public MarkerSymbol Marker
    {
        get => Extended ? MarkerSymbol.None : SymbolOf(Element.Element(C + "marker"));
        set
        {
            if (!Drawn)
                throw new InvalidOperationException("Only the points of a line have markers.");
            ChangeLook(() =>
            {
                var marker = Editing.SheetSections.Child(Element, "marker", Series);
                if (value == MarkerSymbol.None)
                {
                    marker.ReplaceNodes(new XElement(C + "symbol", new XAttribute("val", "none")));
                    return;
                }
                if (value == MarkerSymbol.Automatic)
                    marker.Elements(C + "symbol").Remove();
                else
                    Set(marker, "symbol", value.ToString().ToLowerInvariant(), ChartXml.Marker);
                if (marker.Element(C + "size") == null)
                    Set(marker, "size", "5", ChartXml.Marker);
                if (marker.Element(C + "spPr") == null && !chart.IsPlain)
                {
                    Put(marker, ChartMarkup.Parse(ChartMarkup.MarkerLook(Index)), ChartXml.Marker);
                    chart.Freshen(marker, true);
                }
                if (Group.Name.LocalName == "lineChart")
                    Set(Group, "marker", true, ChartXml.Group);
            });
        }
    }

    internal static MarkerSymbol SymbolOf(XElement? marker) => Val(marker, "symbol") switch
    {
        "none" => MarkerSymbol.None, "circle" => MarkerSymbol.Circle, "square" => MarkerSymbol.Square, "diamond" => MarkerSymbol.Diamond, "triangle" => MarkerSymbol.Triangle, "x" => MarkerSymbol.X,
        "star" => MarkerSymbol.Star, "dot" => MarkerSymbol.Dot, "dash" => MarkerSymbol.Dash, "plus" => MarkerSymbol.Plus, "picture" => MarkerSymbol.Picture, _ => MarkerSymbol.Automatic,
    };

    /// <summary>The size of the markers in points, 2 to 72.</summary>
    public int MarkerSize
    {
        get => (int)(Number(Element.Element(C + "marker"), "size") ?? 5);
        set
        {
            if (value is < 2 or > 72)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A marker is 2 to 72 points large.");
            ChangeMarker(() => Set(MarkerElement, "size", value.ToString(CultureInfo.InvariantCulture), ChartXml.Marker));
        }
    }

    /// <summary>The chart it is of.</summary>
    internal Chart Holder => chart;

    /// <summary>What is said of markers that are automatic, until something is.</summary>
    XElement? loose;

    XElement MarkerElement => Element.Element(C + "marker") is { } marker ? Val(marker, "symbol") != "none" ? marker : throw new InvalidOperationException("The series has no markers.")
        : Drawn && !Extended ? loose ??= new XElement(C + "marker") : throw new InvalidOperationException("The series has no markers.");

    void ChangeMarker(Action change) => ChangeLook(() =>
    {
        change();
        if (loose is { Parent: null, HasElements: true } made && Element.Element(C + "marker") == null)
            Put(Element, made, Series);
    });

    /// <summary>The fill and the line of the markers.</summary>
    public ShapeLook MarkerLook => new(() => MarkerElement, "spPr", ChangeMarker, 9525, ChartXml.Marker) { Home = chart.Home };

    /// <summary>What is said of the look of the markers; null for nothing.</summary>
    internal XElement? MarkerSaid => Element.Element(C + "marker")?.Element(C + "spPr");

    /// <summary>Whether the series has a name, be it an empty one.</summary>
    internal bool IsNamed => Extended ? Name.Length > 0 : (Element.Element(C + "tx") ?? ChartCaches.AsideOf(Element, "tx")) != null;

    /// <summary>Takes the name away: the chart calls the series by its number then.</summary>
    internal void Unname() => chart.Change(() => Element.Elements(C + "tx").Remove(), true);

    /// <summary>Names the series by a cell that is not there, as a macro can (measured: Excel takes the reference and shows #REF!).</summary>
    internal void NameAfter(string reference) => chart.Change(() => Put(Element, new XElement(C + "tx", new XElement(C + "strRef", new XElement(C + "f", reference))), Series), true);

    /// <summary>Whether the line goes in curves from point to point.</summary>
    public bool Smooth
    {
        get => Group.Name.LocalName is "lineChart" or "scatterChart" && chart.Says(Element, "smooth");
        set
        {
            if (Group.Name.LocalName is not ("lineChart" or "scatterChart"))
                throw new InvalidOperationException("Only a line can be smooth.");
            chart.Change(() => Set(Element, "smooth", value, Series));
        }
    }

    /// <summary>Whether columns of negative values are drawn in the background's color.</summary>
    public bool InvertsNegative
    {
        get => Group.Name.LocalName is "barChart" or "bar3DChart" or "bubbleChart" && chart.Says(Element, "invertIfNegative");
        set
        {
            if (Group.Name.LocalName is not ("barChart" or "bar3DChart" or "bubbleChart"))
                throw new InvalidOperationException("Only columns, bars and bubbles can be inverted.");
            chart.Change(() => Set(Element, "invertIfNegative", value, Series));
        }
    }

    /// <summary>The color of the columns of negative values where the series inverts them (<see cref="InvertsNegative"/>); null for that of the background.</summary>
    public StyleColor? NegativeColor
    {
        get => NegativeFill?.Descendants().FirstOrDefault(e => e.Name.LocalName == "solidFill") is { } fill ? ShapeColors.Read(fill) : null;
        set
        {
            if (Group.Name.LocalName is not ("barChart" or "bar3DChart" or "bubbleChart"))
                throw new InvalidOperationException("Only columns, bars and bubbles can be inverted.");
            chart.Change(() =>
            {
                NegativeFill?.Remove();
                if (value is not { } color)
                    return;
                XNamespace older = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
                var all = Element.Element(C + "extLst");
                if (all == null)
                    Element.Add(all = new XElement(C + "extLst"));
                var one = all.Elements(C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Inverted);
                if (one == null)
                    all.AddFirst(one = new XElement(C + "ext", new XAttribute("uri", Inverted), new XAttribute(XNamespace.Xmlns + "c14", older.NamespaceName)));
                one.Add(new XElement(older + "invertSolidFillFmt", new XElement(older + "spPr", ShapeColors.Fill(color))));
            });
        }
    }

    const string Inverted = "{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}";

    XElement? NegativeFill => Element.Element(C + "extLst")?.Elements(C + "ext").FirstOrDefault(e => (string?)e.Attribute("uri") == Inverted)?.Elements().FirstOrDefault(e => e.Name.LocalName == "invertSolidFillFmt");

    /// <summary>How far the slices of a pie are drawn out, in percent of its radius: 0 to 400.</summary>
    public int Explosion
    {
        get => (int)(Number(Element, "explosion") ?? 0);
        set
        {
            if (Group.Name.LocalName is not ("pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart"))
                throw new InvalidOperationException("Only the slices of a pie can be drawn out.");
            if (value is < 0 or > 400)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Slices are drawn out by 0 to 400 percent.");
            chart.Change(() => Set(Element, "explosion", value == 0 ? null : value.ToString(CultureInfo.InvariantCulture), Series));
        }
    }

    /// <summary>
    /// A point of the series by its number from 0, to give it a look of its own. The points of a treemap or a sunburst are the
    /// parts of all its levels, a branch before those in it: 0 is the first branch, 1 its first part.
    /// </summary>
    public ChartPoint Point(int index)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        return new ChartPoint(chart, this, index);
    }

    /// <summary>What the labels of the points say; null for a series without labels.</summary>
    public DataLabels? Labels
    {
        get
        {
            if (Extended)
                return ExtendedCharts.Labels(Element, chart.Sheet.Workbook.Culture);
            if (Element.Element(C + "dLbls") is not { } labels || Flag(labels, "delete", false))
                return null;
            var shown = ReadLabels(labels);
            return Says(shown) || LabelCells != null ? shown : null;
        }
        set
        {
            if (Extended)
            {
                ExtendedCharts.SetLabels(chart, Element, value);
                return;
            }
            if (value is { } asked)
                CheckLabels(asked);
            var cells = LabelCells != null;
            chart.Change(() =>
            {
                if (value is not { } labels || !Says(labels) && !cells)
                {
                    Element.Elements(C + "dLbls").Remove();
                    ChartExtensions.Remove(Element, "datalabelsRange");
                    return;
                }
                // New ones stand where the chart's style has them.
                if (Element.Element(C + "dLbls") == null && labels.Position == DataLabelPosition.Automatic)
                    labels = labels with { Position = chart.LabelPlaceIn(Group) };
                WriteLabels(Element.Element(C + "dLbls") ?? Label(true), labels, ChartXml.Labels);
            }, cells);
        }
    }

    internal static readonly string?[] Places = [null, "ctr", "inEnd", "inBase", "outEnd", "t", "b", "l", "r", "bestFit"];

    /// <summary>The places a kind of chart has for its labels: Excel does not open a file with another.</summary>
    static DataLabelPosition[] Allowed(XElement group) => group.Name.LocalName switch
    {
        "barChart" when Val(group, "grouping") is "stacked" or "percentStacked" => [DataLabelPosition.Automatic, DataLabelPosition.Center, DataLabelPosition.InsideEnd, DataLabelPosition.InsideBase],
        "barChart" => [DataLabelPosition.Automatic, DataLabelPosition.Center, DataLabelPosition.InsideEnd, DataLabelPosition.InsideBase, DataLabelPosition.OutsideEnd],
        "lineChart" or "scatterChart" or "bubbleChart" or "stockChart" => [DataLabelPosition.Automatic, DataLabelPosition.Center, DataLabelPosition.Above, DataLabelPosition.Below, DataLabelPosition.Left, DataLabelPosition.Right],
        "pieChart" or "pie3DChart" or "ofPieChart" => [DataLabelPosition.Automatic, DataLabelPosition.Center, DataLabelPosition.InsideEnd, DataLabelPosition.OutsideEnd, DataLabelPosition.BestFit],
        "radarChart" => [DataLabelPosition.Automatic, DataLabelPosition.OutsideEnd],
        _ => [DataLabelPosition.Automatic],
    };

    XElement LabelElement => Element.Element(Extended ? ExtendedXml.Cx + "dataLabels" : C + "dLbls") ?? throw new InvalidOperationException("The series has no labels.");

    /// <summary>How the letters of the labels look.</summary>
    public ChartText LabelText => new(() => LabelElement, c => chart.Change(c), Extended ? ExtendedXml.Labels : ChartXml.Labels);

    public ShapeLook LabelLook => new(() => LabelElement, "spPr", c => chart.Change(c), 9525, Extended ? ExtendedXml.Labels : ChartXml.Labels) { Home = chart.Home };

    /// <summary>Whether the series can have trend lines and error bars: those of stacked kinds, pies and charts in depth cannot.</summary>
    void Measured(bool trend)
    {
        if (Group.Name.LocalName is not ("barChart" or "lineChart" or "areaChart" or "scatterChart" or "bubbleChart" or "stockChart")
            || trend && Val(Group, "grouping") is "stacked" or "percentStacked")
            throw new InvalidOperationException(trend ? "This kind of chart has no trend lines." : "This kind of chart has no error bars.");
    }

    static readonly string[] TrendKinds = ["linear", "exp", "log", "poly", "power", "movingAvg"];

    /// <summary>The lines that show where the values tend to.</summary>
    public IReadOnlyList<Trendline> Trendlines => [.. Element.Elements(C + "trendline").Select(t => new Trendline((TrendlineKind)Math.Max(0, Array.IndexOf(TrendKinds, Val(t, "trendlineType"))), (int)(Number(t, "order") ?? Number(t, "period") ?? 2))
    {
        Name = t.Element(C + "name")?.Value, Forward = Number(t, "forward") ?? 0, Backward = Number(t, "backward") ?? 0, Intercept = Number(t, "intercept"),
        ShowEquation = chart.Says(t, "dispEq"), ShowRSquared = chart.Says(t, "dispRSqr"),
    })];

    /// <summary>Adds a line that shows where the values tend to.</summary>
    public void AddTrendline(Trendline line)
    {
        ArgumentNullException.ThrowIfNull(line);
        Checked(line);
        chart.Change(() =>
        {
            var made = chart.Made(ChartMarkup.Trend(line, TrendKinds[(int)line.Kind], Index));
            if (Element.Elements(C + "trendline").LastOrDefault() is { } last)
                last.AddAfterSelf(made);
            else
                Put(Element, made, Series);
        });
    }

    void Checked(Trendline line)
    {
        Measured(true);
        if (line.Kind == TrendlineKind.Polynomial && line.Order is < 2 or > 6)
            throw new ArgumentOutOfRangeException(nameof(line), line.Order, "A polynomial has a degree of 2 to 6.");
        if (line.Kind == TrendlineKind.MovingAverage && line.Order < 2)
            throw new ArgumentOutOfRangeException(nameof(line), line.Order, "A moving average takes 2 values at least.");
    }

    public void ClearTrendlines() => chart.Change(() => Element.Elements(C + "trendline").Remove());

    static readonly string[] Amounts = ["fixedVal", "percentage", "stdDev", "stdErr", "cust"];

    /// <summary>The bars that show how far the values may be off; null for none.</summary>
    public ErrorBars? ErrorBars { get => ErrorsOf(false); set => ErrorsOf(false, value); }

    /// <summary>Moves the series to another place in the order the chart shows them, from 0.</summary>
    public void MoveTo(int place)
    {
        var shown = chart.Series;
        if (place < 0 || place >= shown.Count)
            throw new ArgumentOutOfRangeException(nameof(place), place, "The chart has no such place.");
        chart.Free();
        // Those that are filtered out keep their places between the others.
        var all = chart.AllSeries.ToList();
        chart.Change(() =>
        {
            var (from, to) = (all.FindIndex(s => s.Index == Index), all.FindIndex(s => s.Index == shown[place].Index));
            var moved = all[from];
            all.RemoveAt(from);
            all.Insert(to, moved);
            if (Extended)
            {
                ExtendedCharts.Order(chart, [.. all.Select(s => s.Element)]);
                return;
            }
            for (var i = 0; i < all.Count; i++)
                Set(all[i].Element, "order", i.ToString(CultureInfo.InvariantCulture), Series);
            // The series of a group stand in their order.
            foreach (var group in all.Select(s => s.Group).Distinct().ToList())
            {
                var series = group.Elements(C + "ser").OrderBy(s => Number(s, "order") ?? 0).ToList();
                if (series.Count == 0)
                    continue;
                var before = group.Elements(C + "ser").First().PreviousNode;
                foreach (var one in series)
                    one.Remove();
                if (before != null)
                    before.AddAfterSelf(series);
                else
                    group.AddFirst(series);
            }
        });
    }

    /// <summary>Takes the series out of the chart.</summary>
    public void Delete()
    {
        var kind = Kind;
        chart.Change(() =>
        {
            if (Extended)
                ExtendedCharts.Remove(chart, Element);
            else
                ChartKinds.Remove(chart, Element);
        }, true);
        chart.Remember(kind);
    }

    public override string ToString() => $"{(Name.Length > 0 ? Name : "Series " + (Index + 1).ToString(CultureInfo.InvariantCulture))}: {Values}";
}

/// <summary>A point of a series: a column, a slice, a place on a line. It looks as its series until it is given a look of its own.</summary>
public sealed partial class ChartPoint
{
    readonly Chart chart;
    readonly ChartSeries series;

    internal ChartPoint(Chart chart, ChartSeries series, int index)
    {
        this.chart = chart;
        this.series = series;
        Index = index;
    }

    public int Index { get; }

    XElement? Own => series.Extended ? series.Element.Elements(ExtendedXml.Cx + "dataPt").FirstOrDefault(p => ExtendedXml.Number(p, "idx") == Index) : series.Element.Elements(C + "dPt").FirstOrDefault(p => Number(p, "idx") == Index);

    /// <summary>What is said of the point alone; null for nothing.</summary>
    internal XElement? Said => series.Extended ? null : Own;

    /// <summary>The point's element, made with the look of the series where it has none.</summary>
    /// <param name="look">Whether it gets the fill and the line of the series: not where its marker alone is another one.</param>
    XElement Made(bool look = true)
    {
        if (Own is { } own)
        {
            if (look && !series.Extended && own.Element(C + "spPr") == null && series.Element.Element(C + "spPr") is { } usual)
                Put(own, new XElement(usual), Point);
            return own;
        }
        if (series.Extended)
            return ExtendedCharts.Point(series.Element, Index);
        var kind = series.Group.Name.LocalName;
        var made = new XElement(C + "dPt", new XElement(C + "idx", new XAttribute("val", Index.ToString(CultureInfo.InvariantCulture))),
            kind is "barChart" or "bar3DChart" or "bubbleChart" ? new XElement(C + "invertIfNegative", new XAttribute("val", "0")) : null,
            look && series.Drawn && series.Element.Element(C + "marker") is { } marker ? new XElement(marker) : null, new XElement(C + "bubble3D", new XAttribute("val", "0")),
            look && series.Element.Element(C + "spPr") is { } properties ? new XElement(properties) : null);
        // The points stand in their order, before the labels.
        if (series.Element.Elements(C + "dPt").LastOrDefault(p => Number(p, "idx") < Index) is { } before)
            before.AddAfterSelf(made);
        else if (series.Element.Elements(C + "dPt").FirstOrDefault() is { } after)
            after.AddBeforeSelf(made);
        else
            Put(series.Element, made, Series);
        return made;
    }

    /// <summary>The fill and the line of the point.</summary>
    public ShapeLook Look => new(() => Own ?? series.Element, "spPr", change => chart.Change(() =>
    {
        Made();
        change();
    }), series.Extended ? 9525 : 28575, series.Extended ? ["spPr", "extLst"] : Point) { Home = chart.Home };

    /// <summary>How far a slice of a pie is drawn out, in percent of its radius.</summary>
    public int Explosion
    {
        get => (int)(Number(Own, "explosion") ?? series.Explosion);
        set
        {
            if (value is < 0 or > 400)
                throw new ArgumentOutOfRangeException(nameof(value), value, "Slices are drawn out by 0 to 400 percent.");
            chart.Classic("slices to draw out");
            if (series.Group.Name.LocalName is not ("pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart"))
                throw new InvalidOperationException("Only the slices of a pie can be drawn out.");
            chart.Change(() => Set(Made(), "explosion", value.ToString(CultureInfo.InvariantCulture), Point));
        }
    }
}
