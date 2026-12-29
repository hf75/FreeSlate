using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Pptx.Charts;

// What the parts of a chart look like after all they inherit, as they are drawn, for those who say it in another format.
public sealed partial class ChartRenderer
{
    /// <summary>Says a chart of a size in points in another form; null for one that cannot be read, and for the kinds of Office 2016.</summary>
    internal T? Said<T>(double widthPt, double heightPt, Func<Looks, T?> say) where T : class
    {
        var (previous, patterns) = (text.ColorOverride, paint.Patterns);
        try
        {
            Draw(widthPt, heightPt, 0, 0);
            return model == null || ex != null ? null : say(new Looks(this));
        }
        finally
        {
            (text.ColorOverride, paint.Patterns) = (previous, patterns);
        }
    }

    /// <summary>A label of points: what it shows, where, and how.</summary>
    /// <param name="Own">Its own text, null where it shows the point's.</param>
    /// <param name="Turn">By how many degrees it is turned clockwise.</param>
    internal sealed record LabelLook(bool Value, bool Category, bool Series, bool Percent, bool Bubble, bool Key, string Separator, string? Position, string? Format,
        TextRenderer.RunLook Letters, TextRenderer.Looks? Own, string? Words, Fill Fill, Outline? Line, double Turn, bool Stacked);

    /// <summary>A mark at points: its sign as Office calls it, its size in points and its paint.</summary>
    internal sealed record MarkerLook(string Symbol, double Size, Fill Fill, Outline? Line, XElement Element);

    /// <summary>The axes whose names were broken into lines to find room.</summary>
    readonly HashSet<int> broken = [];

    void Broke(AxisLayout layout)
    {
        if (!layout.Axis.IsValue && layout.Labels.Zip(layout.Names).Any(pair => pair.First.Contains('\n') && !pair.Second.Contains('\n')))
            broken.Add(layout.Axis.Id);
    }

    // What the constructor was given, for those within.
    TextRenderer Writer => text;
    string Source => chartPart;
    bool OfWord => slide.Presentation.Word;

    internal sealed class Looks(ChartRenderer chart)
    {
        public ChartModel Model => chart.model;
        public string Part => chart.Source;
        public (double Width, double Height) Size => (chart.width, chart.height);

        /// <summary>The colors the chart's theme and its own mapping give.</summary>
        public ColorContext Colors => chart.colors;

        /// <summary>The fill and the line of a part (c:spPr) over what it has without.</summary>
        (Fill Fill, Outline? Line) Area(XElement? spPr, Fill? fill = null, List<(XElement, ColorContext)>? line = null)
        {
            var layers = new List<(XElement, ColorContext)>(line ?? []);
            if (spPr?.Element(Ns.A + "ln") is { } own)
                layers.Add((own, chart.colors));
            return (FillReader.FindFill(spPr) is { } said ? chart.ReadFill(said) : fill ?? Drawing.Fill.None, layers.Count > 0 ? OutlineReader.Merge(layers) : null);
        }

        public (Fill Fill, Outline? Line) Of(XElement? holder) => Area(holder?.Element(Ns.C + "spPr"));

        /// <summary>The whole chart's ground.</summary>
        public (Fill Fill, Outline? Line) Ground => chart.legacy != null && chart.LegacyChartArea() is var (fill, line) ? Area(Model.ChartSpace.Element(Ns.C + "spPr"), fill, line) : Area(Model.ChartSpace.Element(Ns.C + "spPr"));

        /// <summary>The ground of the box of the axes.</summary>
        public (Fill Fill, Outline? Line) Plot => Area(Model.PlotArea?.Element(Ns.C + "spPr"), chart.legacy != null && !Model.Groups.Exists(g => g.IsPie) ? chart.LegacyPlotArea() : null);

        /// <summary>A wall or the floor of a chart in depth.</summary>
        public (Fill Fill, Outline? Line) Wall(string name)
        {
            var wall = Model.Chart.Element(Ns.C + name);
            var (fill, line) = Area(wall?.Element(Ns.C + "spPr"), chart.legacy is { Level: >= 4 } && chart.OfWord ? chart.LegacyPlotArea() : null);
            return (fill, name == "floor" ? chart.FloorLine(wall) ?? line : line);
        }

        public Fill Read(XElement fill) => chart.ReadFill(fill);

        /// <summary>The letters of a part: "legend", "valueAxis", "categoryAxis", "seriesAxis", "dataTable" or "dataLabel".</summary>
        public TextRenderer.RunLook Letters(XElement? holder, string part)
        {
            const double size = 10;
            return chart.Writer.LettersOf(chart.Layers(chart.DefRPr(holder?.Element(Ns.C + "txPr")), part, chart.legacy != null ? chart.LegacyText(part, size) : new XElement(Ns.A + "defRPr", new XAttribute("sz", "1000"))));
        }

        /// <summary>The letters all of the chart begins with.</summary>
        public TextRenderer.RunLook Usual => Letters(null, "chart");

        /// <summary>Whether the names at an axis are broken into lines.</summary>
        public bool Breaks(ChartAxis axis) => chart.broken.Contains(axis.Id);

        /// <summary>How a text is turned, in degrees clockwise, and whether its letters stand one upon the other.</summary>
        public static (double Turn, bool Stacked) Turn(XElement? holder, double otherwise = 0) => Turned(holder?.Element(Ns.A + "bodyPr"), otherwise);

        /// <summary>The text of an element's own, or the words that stand for it.</summary>
        TextRenderer.Looks Text(XElement? element, string words, Func<XElement?, List<XElement?>> under)
        {
            var (rich, txPr) = (element?.Element(Ns.C + "tx")?.Element(Ns.C + "rich"), element?.Element(Ns.C + "txPr"));
            if (rich == null)
                return chart.Writer.LooksOf(Words(words), under(chart.DefRPr(txPr)), paragraphs: true);
            var first = chart.DefRPr(rich);
            return chart.Writer.LooksOf(rich, first != null ? under(first) : [BareText], paragraphs: first == null);
        }

        /// <summary>The chart's title; null where it has none.</summary>
        public TextRenderer.Looks? Title => chart.TitleWords() is { } words ? Text(Model.Title, words, chart.TitleLayers) : null;

        public TextRenderer.Looks? TitleOf(ChartAxis axis) => axis.Title is { } title ? Text(title, chart.AxisTitleWords(title), chart.AxisTitleLayers) : null;

        /// <summary>The label that names the unit of an axis, and its text; null where it has none.</summary>
        public (XElement Label, TextRenderer.Looks Text)? Unit(ChartAxis axis) =>
            chart.UnitLabel(axis) is { } unit && axis.Element.Element(Ns.C + "dispUnits")?.Element(Ns.C + "dispUnitsLbl") is { } label ? (label, Text(label, unit.Text, chart.UnitLayers)) : null;

        /// <summary>What the numbers at an axis are divided by.</summary>
        public static double Divisor(ChartAxis axis) => DisplayUnit(axis);

        public Outline Line(ChartAxis axis) => chart.AxisOutline(axis);

        public Outline Grid(XElement gridlines) => chart.GridOutline(gridlines);

        /// <summary>The format of the numbers at an axis: its own, or that of the values it shows; null where nothing says one.</summary>
        public string? Format(ChartAxis axis)
        {
            if (axis.OwnFormat != null)
                return axis.OwnFormat;
            var groups = Model.Groups.Where(g => g.AxisIds.Contains(axis.Id)).ToList();
            if (!axis.IsValue)
                return groups.SelectMany(g => g.Series).FirstOrDefault(s => s.CategoryNumbers.Count > 0)?.CategoryFormatCode;
            return groups.Count > 0 && groups.TrueForAll(g => g.PercentStacked) ? "0%" : groups.Select(g => g.FormatAlong(axis)).FirstOrDefault(f => f != null);
        }

        public Fill Fill(ChartGroup group, ChartSeries series, int point) => chart.PointFill(group, series, point);

        /// <summary>The line of a series that is one, or the edge of its bars, areas, slices or bubbles; of a point, −1 for the series.</summary>
        public Outline? Outline(ChartGroup group, ChartSeries series, int point) => group.HasLines ? chart.SeriesOutline(group, series, point) : chart.PointOutline(series, point);

        /// <summary>How a bar is painted that goes below zero, where its series turns the colors of those round; null for all others.</summary>
        public (Fill Fill, Outline? Line)? Inverted(ChartGroup group, ChartSeries series, int point) =>
            group.IsBar && point >= 0 && point < series.Values.Count && series.Values[point] < 0 ? chart.Inverted(series, point) : null;

        /// <summary>The points a pie of pie or a bar of pie shows beside it.</summary>
        public static HashSet<int> Beside(ChartGroup group, ChartSeries series) => SecondPlot(group, [.. series.Values.Select(v => Math.Abs(v ?? 0))]);

        public static bool Varied(ChartGroup group) => ChartRenderer.Varied(group);

        /// <summary>The mark of a series or of one of its points; null for none.</summary>
        public MarkerLook? Marker(ChartGroup group, ChartSeries series, int point)
        {
            var usual = chart.Marker(group, series);
            if ((point < 0 ? usual : chart.PointMarker(series, point, usual)) is not { } marker)
                return null;
            var (line, number) = (chart.SeriesOutline(group, series, point), point >= 0 && Varied(group) ? point : series.Index);
            var symbol = ChartModel.Val(marker, "symbol") is { } said and not "auto" ? said : MarkerCycle[number % MarkerCycle.Length];
            var spPr = marker.Element(Ns.C + "spPr");
            var filled = chart.PointFill(group, series, point);
            var fill = FillReader.FindFill(spPr) is { } own ? chart.ReadFill(own) : filled is NoFill ? new SolidFill(line?.Fill is SolidFill solid ? solid.Color : RgbColor.Black) : filled;
            var layers = new List<(XElement, ColorContext)>();
            if (chart.legacy != null)
                layers.Add(chart.LegacyMarkerEdge(line is { Visible: true, Fill: SolidFill plain } ? plain.Color : chart.AutoColor(number)));
            if (spPr?.Element(Ns.A + "ln") is { } edge)
                layers.Add((edge, chart.colors));
            return new MarkerLook(symbol, chart.MarkerSize(marker, line), fill, layers.Count > 0 ? OutlineReader.Merge(layers) : null, marker);
        }

        /// <summary>The label of a point, or that all points of the series have (−1); null for none.</summary>
        public LabelLook? Label(ChartGroup group, ChartSeries series, int point)
        {
            if (chart.DataLabel(group, series, point) is not { } spec)
                return null;
            var layers = new[] { point < 0 ? null : series.Labels.Own.GetValueOrDefault(point), series.Labels.All, group.Element.Element(Ns.C + "dLbls") }.Where(l => l != null).ToList();
            XElement? Child(string name) => layers.Select(l => l!.Element(Ns.C + name)).FirstOrDefault(e => e != null);
            var letters = Letters(Child("txPr")?.Parent, "dataLabel");
            var (fill, line) = Area(spec.SpPr);
            var rich = layers[0]!.Element(Ns.C + "tx")?.Element(Ns.C + "rich") is { } own && point >= 0
                ? chart.Writer.LooksOf(chart.FieldsFilled(own, group, series, point, spec.FormatCode, series.LabelTexts.GetValueOrDefault(point.ToString(System.Globalization.CultureInfo.InvariantCulture))),
                    chart.Layers(chart.DefRPr(Child("txPr")), "dataLabel", chart.legacy != null ? chart.LegacyText("dataLabel", 10) : new XElement(Ns.A + "defRPr", new XAttribute("sz", "1000"))), paragraphs: false) : null;
            return new LabelLook(spec.Value, spec.Category, spec.Series, spec.Percent, spec.BubbleSize, spec.Key != null, spec.Separator, spec.Position, spec.FormatCode, letters, rich,
                spec.Text ?? spec.RangeText, fill, line, spec.Turn, Turned(spec.Body, 0).Stacked);
        }

        /// <summary>A name of a point as the chart shows it.</summary>
        public string Category(ChartSeries series, int point) => chart.CategoryName(series, point);

        public Outline Trend(XElement trendline, ChartGroup group, ChartSeries series) => chart.TrendOutline(trendline, group, series);

        /// <summary>Where the words at a trend line of a series begin where nothing says a place; null where none are drawn.</summary>
        public (double X, double Y)? WordsAt(ChartSeries series, XElement trendline)
        {
            if (!drawn)
            {
                chart.Render(chart.width, chart.height, 0, 0);
                drawn = true;
            }
            return chart.equations.TryGetValue((series.Index, trendline.ElementsBeforeSelf(trendline.Name).Count()), out var box) ? (box.X, box.Y) : null;
        }

        bool drawn;

        /// <summary>
        /// The format that shows the numbers of a trend line's words about as short as Office does without one, for programs that show all their digits: four decimals, or powers of ten where these say
        /// nothing; null where the numbers are short by themselves.
        /// </summary>
        public static string? Short(XElement trendline, ChartGroup group, ChartSeries series, bool squared)
        {
            var numbers = new List<double>();
            string Take(double number)
            {
                numbers.Add(Math.Abs(number));
                return "";
            }
            if (Fit(trendline, DataPoints(group, series), Take, Take) is not { } fit)
                return null;
            if (squared && fit.RSquared is { } likeness)
                numbers.Add(likeness);
            numbers.RemoveAll(n => n == 0 || !double.IsFinite(n));
            return numbers.TrueForAll(n => Math.Abs(n - Math.Round(n, 4)) <= 1e-12 * n) ? null : numbers.Exists(n => n < 0.001) ? "0.0000E+00" : "0.0000";
        }

        public Outline Mean(XElement mean, ChartGroup group, ChartSeries series) => chart.MeanOutline(mean, group, series);

        public static XElement? Bars(ChartGroup group, ChartSeries series, bool alongX) => ErrorBars(group, series, alongX);

        /// <summary>From where to where the error bars of a series reach at each point, and the point between them.</summary>
        public static List<(double Low, double Middle, double High)?> Reaches(ChartGroup group, ChartSeries series, XElement bars, bool alongX) => ErrorRanges(group, series, bars, alongX);

        /// <summary>A line that is black and thin where nothing is said of it: those of error bars and of the spans of stocks.</summary>
        public Outline Thin(XElement? holder) => holder?.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } line ? OutlineReader.Merge([(line, chart.colors)])!
            : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");

        /// <summary>The colors of the steps of a surface, from below, each with its line.</summary>
        public List<(Fill Fill, Outline? Line)> Steps(ChartGroup group)
        {
            var bands = Bands(chart.SurfaceScale(group));
            return [.. bands.Select((_, i) => (Wired(group) ? Drawing.Fill.None : chart.BandFill(group, i, bands.Count), chart.BandLine(group, i, bands.Count)))];
        }

        /// <summary>From where a chart in depth is seen: around its upright axis and from above, in degrees, and how strong it narrows.</summary>
        public (double X, double Y, bool RightAngles, double Perspective) View
        {
            get
            {
                var view = View3D.Read(Model, Model.Groups.Exists(g => g.IsPie));
                return (view.RotX, view.RotY, view.RightAngleAxes, view.Perspective);
            }
        }

        /// <summary>Where the plot area stands that somebody has laid out, in points, and whether that is the box of the axes alone.</summary>
        public (double X, double Y, double W, double H, bool Inner)? Layout => chart.PlotLayout() is var (box, inner) ? (box.X, box.Y, box.W, box.H, inner) : null;

        /// <summary>Where a title or the legend begins that somebody has moved, in points, with the size it was given.</summary>
        public (double X, double Y, double? W, double? H)? Place(XElement? element) =>
            chart.ManualPosition(element, -1, -1) is { } box ? (box.X, box.Y, box.W < 0 ? null : box.W, box.H < 0 ? null : box.H) : null;
    }
}
