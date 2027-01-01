using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx.Layout;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Renders a DrawingML chart (c:chartSpace) as SVG from the values cached in the chart part (catalog: chart.*).
/// The automatic layout reproduces PowerPoint's, measured with a calibration deck whose plot areas, legends and
/// titles were colored and compared with the positions PowerPoint reports through COM. Lengths are points in the
/// frame's coordinates (s = font size, L = line height of the element's font); the SVG is written in pixels.
/// </summary>
public sealed partial class ChartRenderer(SlideContext slide, SvgPaint paint, TextRenderer text, string chartPart)
{
    const double PxPerPt = 96.0 / 72;

    // Measured automatic layout constants.
    const double EdgeGap = 6;                 // title and legend from the chart edge
    const double PlotGap = 11;                // plot area from the chart edge, the title and the legend
    const double LabelReach = 1;              // how far the first and last category labels reach into that gap
    const double LabelBleed = 4.5;            // axis labels may reach this far past the plot area's outer edge
    const double LabelColumnGap = 1.5;        // between the labels of two axes on one side, beside the gap those of the outer keep
    // Outer category levels beside a vertical axis on the left take a column each beyond the categories' own labels,
    // the names turned to read upwards (measured with Word's docx/local/mlv-*: Calibri at 6 to 18 pt, Arial and Times
    // New Roman at 12 pt, within 0.2 pt): from the labels LevelPad, then per level LevelGap line heights, the line
    // and LevelPad again; the outermost column ends LevelBleed past the plot area's outer edge.
    const double LevelPad = 0.78, LevelGap = 0.764, LevelBleed = 6;
    const double LegendRowPadding = 6;        // added to 0.99 L of each line per legend row
    const double LegendTextRest = 1.5;        // what stays free beside the widest text a legend may have
    const int LegendLetters = 511;            // the most letters of a name in a legend
    const double LegendKey = 0.45;            // × L, square legend keys
    const double LegendKeyLeft = 0.275;       // × L from the entry to a square key
    const double LegendText = 0.923;          // × L from the entry to the text after a square key
    // Line keys keep their size at every font size (measured with legends of 7 to 24 pt): a 12 pt key box, the line
    // centered 12.79 pt from the entry's edge and 19.1 pt long, the text at 24.31 pt (points).
    const double LegendLineKey = 12, LegendLineCenter = 12.79, LegendLineHalf = 9.56, LegendLineText = 24.31;
    // Legends with a dashed line (a series' or trendline's) give every entry a longer key, also of a fixed size (points).
    const double LongKeyLineFrom = 3.05, LongKeyLineTo = 29.31, LongKeyMarker = 17.15, LongKeyText = 31.5;
    const double VerticalLegendPadding = 1.5, VerticalLegendExtra = 3;
    const double TitlePaddingX = 3, TitlePaddingY = 1.5;
    const double TickLength = 3.75;           // 5 px, in the newer kinds of charts
    const double LabelOffset = 3;             // data labels from the end of a bar or a point
    const double PieLabelShare = 0.875, PieLabelMargin = 1.375;   // pies with outside labels: share of half the plot less points
    const double LabelKeyRest = 3;            // beside a label the key has twice its width and this
    const double LabelKeyShift = 0.75;        // its middle this much right of its width before the label's box
    const double BubbleLabelGap = 5.5;        // labels beside a bubble from its edge
    const double CornerRadius = 9.8;          // rounded chart area corners

    /// <summary>
    /// The largest marker and the widest line in the key beside letters of a size, whatever their font (measured in Excel,
    /// PowerPoint and Word in legends and data tables of 7 to 28 pt: xlsx/print/c-keys).
    /// </summary>
    static double KeyMarker(double letters) => Math.Max(1, Math.Floor(0.6 * letters + 1e-6));
    static double KeyLine(double letters) => Math.Max(0.25, letters / 2 - 1);

    static readonly string[] MarkerCycle = ["diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash"];

    readonly StringBuilder defs = new();
    readonly StringBuilder dataLabels = new();
    ChartModel model = null!;

    /// <summary>Every series' place in plot order (a:chart seriesIdx of chart builds).</summary>
    Dictionary<ChartSeries, int> plotOrder = [];

    /// <summary>The chart group of every series.</summary>
    Dictionary<ChartSeries, ChartGroup> groupOf = [];
    XElement? chartStyle;
    XElement? colorStyle;

    /// <summary>
    /// How many colors a color style that varies one color spreads where the chart's series do not say (an Office 2016
    /// chart's frame sets it; see AutoColor).
    /// </summary>
    int? paletteSize;
    CultureInfo culture = CultureInfo.InvariantCulture;
    ColorContext colors = null!;
    double width, height;
    double originX, originY;

    /// <summary>The length the largest bubble is measured against (see <see cref="BubbleDiameter"/>), in points.</summary>
    double bubbleReference;

    sealed record Box(double X, double Y, double W, double H)
    {
        public double Right => X + W;
        public double Bottom => Y + H;
    }

    sealed class TitleLayout
    {
        public required TextBlock Text { get; init; }
        public required Box Box { get; set; }
        public bool Overlay { get; init; }
        public XElement? SpPr { get; init; }

        /// <summary>The box the plot and the legend keep below where it is not the title's own: Word's automatic one.</summary>
        public Box? Room { get; init; }

        /// <summary>Where the room the title takes ends.</summary>
        public double Bottom => (Room ?? Box).Bottom;
    }

    /// <summary>
    /// A legend entry. Series with a visible line get a wide line key; line-type series without a line (markers only,
    /// stock series) keep the square key's width and show just their marker there (measured).
    /// </summary>
    sealed record LegendEntry(string Text, Fill Fill, Outline? Outline, bool LineKey, XElement? Marker, int MarkerIndex, bool MarkerOnly = false, bool Circle = false)
    {
        /// <summary>The text's lines where a legend of a given size wraps it; the key stands at the first.</summary>
        public IReadOnlyList<string>? Lines { get; init; }

        /// <summary>The color of the place of what the entry stands for, which the effects of its style take.</summary>
        public RgbColor Place { get; init; }

        /// <summary>Whether it stands for a point whose color is that of its place (see <see cref="ChartRenderer.Varied"/>).</summary>
        public bool Varied { get; init; }

        /// <summary>The place of the series it stands for among all, and of the point of it; −1 for none.</summary>
        public (int Series, int Point) Of { get; init; } = (-1, -1);

        /// <summary>The place among all trend lines of the chart of the one it stands for; −1 for none.</summary>
        public int Trend { get; init; } = -1;
    }

    sealed class LegendLayout
    {
        public required string Position { get; init; }
        public required TextStyle Style { get; init; }
        public required List<LegendEntry> Entries { get; init; }
        public required Box Box { get; set; }
        public bool Overlay { get; init; }
        public XElement? SpPr { get; init; }
        public List<(LegendEntry Entry, double X, double RowCenter)> Placed { get; } = [];

        /// <summary>Legends with a dashed line key (a series' or a trendline's) give every entry a longer key (31.5 pt, measured).</summary>
        public bool LongKeys { get; init; }

        /// <summary>Whether bars have keys as wide as the lines beside them (see <see cref="KeysBesideLines"/>).</summary>
        public bool WideKeys { get; init; }

        /// <summary>The legend of an Office 2016 chart, laid out and drawn with its own metrics (see ExLegend).</summary>
        public bool Ex { get; init; }

        /// <summary>The box the plot keeps away from where it is not the legend's own: Word's automatic one.</summary>
        public Box? Room { get; set; }

        /// <summary>Where the room the legend takes lies.</summary>
        public Box Space => Room ?? Box;

        /// <summary>Whether a legend in the corner is so tall that the plot stands beside it and not below.</summary>
        public bool Beside { get; set; }
    }

    sealed class AxisLayout
    {
        public required ChartAxis Axis { get; init; }
        public required TextStyle Style { get; init; }
        public required List<ChartGroup> Groups { get; init; }
        public bool Visible => !Axis.Deleted;
        public bool HasLabels => Visible && Axis.TickLabelPosition != "none" && !InTable;
        public AxisScale Scale { get; set; }
        public List<string> Labels { get; set; } = [];
        /// <summary>The colors the number format gives the labels ([Red] …), null where it gives none.</summary>
        public List<RgbColor?> LabelColors { get; set; } = [];

        /// <summary>The value axis whose scale this deleted one takes (see AxisChart), else null.</summary>
        public AxisLayout? ScaledWith { get; set; }

        /// <summary>The groups whose values the scale spans, where they are more than its own (see AxisChart), else null.</summary>
        public List<ChartGroup>? RangeGroups { get; set; }

        /// <summary>The category labels before they wrap at a vertical axis (see WrapVerticalLabels).</summary>
        public List<string> Names { get; set; } = [];

        /// <summary>Labels cut short with an ellipsis after their last line.</summary>
        public HashSet<int> Cut { get; } = [];
        public double MaxLabelWidth { get; set; }
        public int Categories { get; set; }

        /// <summary>How many of the categories stand empty behind the last for the trend lines drawn on (see <see cref="EmptyPeriods"/>).</summary>
        public int Ahead { get; set; }

        /// <summary>How many empty categories stand before the first for trend lines drawn back; they are not among <see cref="Categories"/>.</summary>
        public int Lead { get; set; }

        /// <summary>In how many categories the axis is divided.</summary>
        public int Slots => Categories + Lead;

        /// <summary>The groups of multi-level categories' outer levels, innermost first: first and end category, name.</summary>
        public List<List<(int Start, int End, string Name)>> Levels { get; set; } = [];

        /// <summary>The alignment of category labels in their slot (c:lblAlgn: ctr, l, r).</summary>
        public string Align { get; set; } = "ctr";

        /// <summary>The dates its categories are, null where they are none.</summary>
        public DateAxis? Dates { get; set; }

        /// <summary>The label of the date that tells how wide those of its dates may be (see <see cref="DateAxis.Widest"/>).</summary>
        public string WidestDate { get; set; } = "";

        /// <summary>Of how many names one is shown (see FitNames), null where that rule does not hold.</summary>
        public int? NameStep { get; set; }

        /// <summary>The plot area's width without the reach of labels turned upwards, from the pass before (InnerPlot).</summary>
        public double? FlatLength { get; set; }

        /// <summary>The label of the unit its numbers count in, beyond them.</summary>
        public TextBlock? Unit { get; set; }

        /// <summary>The most lines a label has: none where all are empty, as under names of blank cells, which leave only their gap (measured: xlsx/print/c-leftout).</summary>
        public int LabelLines => Labels.Count == 0 ? 1 : Labels.Max(l => l.Length == 0 ? 0 : l.Count(ch => ch == '\n') + 1);
        public bool Between { get; set; } = true;
        public double Start { get; set; }
        public double End { get; set; }

        /// <summary>Label rotation in degrees; negative values rise to the right.</summary>
        public double Rotation { get; set; }

        /// <summary>The labels sit next to an axis line inside the plot area (negative values).</summary>
        public bool Inside { get; set; }

        /// <summary>The side of the plot area the labels stand on, "l", "r", "t" or "b" (see <see cref="LabelSide"/>).</summary>
        public string Side { get; set; } = "";

        /// <summary>How far beyond the plot area's edge the labels begin, where those of another axis stand before them.</summary>
        public double Beyond { get; set; }

        /// <summary>How much shorter the axis was when it was settled which of its labels show (see <see cref="ScaleNear"/>).</summary>
        public double Shorter { get; set; }

        /// <summary>The axis has a title; its labels keep 1.5 pt from it instead of reaching into the margin.</summary>
        public bool Titled { get; set; }

        /// <summary>A data table below the plot area shows the category labels instead of the axis.</summary>
        public bool InTable { get; set; }

        /// <summary>How the labels of an Office 2016 chart's category axis fit (see ExLabels).</summary>
        public ExLabelMode ExMode { get; set; }

        /// <summary>The categories its values are places among, where points stand on such ones (see <see cref="PointsOnNames"/>).</summary>
        public AxisLayout? Among { get; init; }

        /// <summary>The place of a value, which may lie beyond the ends of the axis.</summary>
        public double Map(double value) => Among is { } names ? names.PlaceOf(value) : Math.Clamp(Start + Scale.Fraction(value) * (End - Start), -1e5, 1e5);

        /// <summary>Where a point stands among categories: at that of its number, the first at 1, or of its day.</summary>
        double PlaceOf(double x)
        {
            var place = Groups.Select(g => g.DatePlace).FirstOrDefault(p => p != null) is { } day ? day(x) : x - 1;
            return Math.Clamp(Between ? Boundary(place + 0.5) : Mark(place), -1e5, 1e5);
        }

        /// <summary>A place on the axis, that beyond at its end.</summary>
        public double Held(double place) => Math.Clamp(place, Math.Min(Start, End), Math.Max(Start, End));

        /// <summary>Whether a value lies between the ends of the axis.</summary>
        public bool Holds(double value) => Among != null ? Math.Abs(Held(Map(value)) - Map(value)) < 1e-6 : Scale.Fraction(value) is >= -1e-9 and <= 1 + 1e-9;

        /// <summary>Category boundary <paramref name="i"/> (0 … n) along the axis.</summary>
        public double Boundary(double i) => Start + (i + Lead) * (End - Start) / Math.Max(1, Slots);

        /// <summary>Where the data point of category <paramref name="i"/> sits.</summary>
        public double Center(int i) => Between ? Boundary(i + 0.5) : Mark(i);

        /// <summary>
        /// Where a gridline or a tick mark stands so many categories from the first on: at the boundaries between them, or at their
        /// points where the values cross the axis there.
        /// </summary>
        public double Mark(double place) => Between ? Boundary(place) : Slots > 1 ? Start + (place + Lead) * (End - Start) / (Slots - 1) : (Start + End) / 2;
    }

    /// <summary>SVG content (frame-local pixels) for a chart frame of the given size in points placed at the given slide pixel origin.</summary>
    public string Render(double widthPt, double heightPt, double originXPx, double originYPx)
    {
        var (previous, patterns) = (text.ColorOverride, paint.Patterns);
        try
        {
            return Draw(widthPt, heightPt, originXPx, originYPx);
        }
        finally
        {
            (text.ColorOverride, paint.Patterns) = (previous, patterns);
        }
    }

    string Draw(double widthPt, double heightPt, double originXPx, double originYPx)
    {
        if (!slide.Presentation.Package.Exists(chartPart))
            return "";
        var document = slide.Presentation.Load(chartPart);
        // Office 2016 charts are drawn in a classic chart frame (catalog: chart.ex).
        if (ChartExModel.Read(document) is { } chartEx)
            document = ClassicFrame(ex = chartEx);
        // Patterns are laid from the corner of the chart on.
        paint.Patterns = (ex != null ? paint.NewerPatterns : paint.Patterns)?.From(originXPx, originYPx);
        if (ChartModel.Read(document, slide.Presentation.Culture, leftOutIsNo: ex != null || slide.Presentation.Office2007, date1904: slide.Presentation.Date1904) is not { } read)
            return "";
        model = read;
        var ordered = Xlsx.Charts.ChartXml.Ordered(model.Groups.Select(g => g.Element)).ToList();
        plotOrder = model.AllSeries.ToDictionary(s => s, s => ordered.IndexOf(s.Element));
        groupOf = model.Groups.SelectMany(g => g.Series.Select(s => (Series: s, Group: g))).ToDictionary(p => p.Series, p => p.Group);
        if (Classic)
            PlaceTexts();
        near = ChartRemarks.Read(model.PlotArea, "labels") == "near";
        itself = near && ChartRemarks.Read(model.PlotArea?.Element(Ns.C + "layout"), "placed") == "itself";
        text.ChartPixels = near || slide.Presentation.OpenDocument;
        broken.Clear();
        width = widthPt;
        height = heightPt;
        reach = new Box(0, 0, width, height);
        originX = originXPx;
        originY = originYPx;
        culture = slide.Presentation.Culture;
        chartStyle = Related("chartStyle");
        colorStyle = Related("chartColorStyle");
        // What a chart does not format itself looks like its Office 2007 style, also where the chart has style and color
        // parts, which PowerPoint does not draw by (measured: the same look and colors with and without them; catalog:
        // chart.formatting). Office 2016 charts draw by their style part.
        legacy = ex == null ? Legacy(model.ChartSpace, model.LeftOutIsNo) : null;
        colors = Related("themeOverride") is { } themeOverride ? slide.Colors.WithTheme(slide.Theme.WithOverride(themeOverride)) : slide.Colors;
        // A chart can keep its own color mapping (measured: PowerPoint honors c:clrMapOvr against the slide's).
        if (model.ChartSpace.Element(Ns.C + "clrMapOvr") is { } mapping)
            colors = colors.WithColorMap(mapping.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => KeyValuePair.Create(a.Name.LocalName, a.Value)));
        text.ColorOverride = colors;

        var svg = new StringBuilder();
        // The chart area's corners are rounded by 9.8 pt at every chart size (catalog: chart.part).
        var rounded = model.Says(model.ChartSpace, "roundedCorners");
        (Fill? areaFill, List<(XElement, ColorContext)>? areaLine) = legacy != null ? LegacyChartArea() : (null, null);
        svg.Append(Mark(ChartPartKind.ChartArea, Area(model.ChartSpace.Element(Ns.C + "spPr"), new Box(0, 0, width, height), snap: false, rounded ? CornerRadius : 0, areaFill, areaLine,
            PixelOutline.Rounded), new Box(0, 0, width, height)));

        PlaceButtons();
        var title = BuildTitle();
        var legend = BuildLegend(title);

        // Boundaries the plot area keeps its distance from: the chart edges, the title and the legend.
        Box OuterPlot(LegendLayout? legend)
        {
            double top = above, bottom = Floor, left = beside, right = width;
            if (title is { Overlay: false }) top = title.Bottom;
            if (legend is { Overlay: false })
            {
                switch (legend.Position)
                {
                    case "b": bottom = legend.Space.Y; break;
                    case "t": top = legend.Space.Bottom; break;
                    case "l": left = legend.Space.Right; break;
                    case "r": right = legend.Space.X; break;
                    case "tr" when legend.Beside:
                        (right, top) = (legend.Space.X, top + EdgeGap);
                        break;
                    case "tr":
                        // Next to a corner legend the plot area starts 5 pt below it and ends 17 pt above the bottom.
                        right = legend.Space.X;
                        top = legend.Space.Bottom - 6;
                        bottom = Floor - 6;
                        break;
                }
            }
            return ex != null
                ? ExOuterPlot(title, legend)
                : new Box(left + PlotGap, top + PlotGap, Math.Max(0, right - left - 2 * PlotGap), Math.Max(0, bottom - top - 2 * PlotGap));
        }
        var outer = OuterPlot(legend);

        var body = new StringBuilder();
        var pies = model.Groups.Where(g => g.IsPie).ToList();
        var radars = model.Groups.Where(g => g.IsRadar).ToList();
        var axisGroups = model.Groups.Where(g => !g.IsPie && !g.IsRadar && !g.IsSurface).ToList();
        var (defsBefore, labelsBefore) = (defs.Length, dataLabels.Length);
        if (Chart3D(model.Groups, outer) is { } threeD)
        {
            (axisGroups, radars, pies) = ([], [], []);
            // The legend of a 3D surface lists the bands of its value axis, known only now: the first layout stands
            // beside a legend of bands guessed from the data alone (SurfaceScale). Where the legend of the laid-out
            // bands leaves the plot area other room, the plot area is laid out again beside it (measured:
            // libreoffice/extras-ooxmlexport/tdf128207, a 235 by 154 pt surface whose ten guessed bands take two
            // legend rows: Word's plot area, the 185.94 by 109.26 pt picture of its PDF, reaches 15 pt further down to
            // the one row of 0-2, 2-4, 4-6, 0.15 pt from ours laid out again; its value axis 20.23 pt per step of 2).
            if (surfaceAxis != null && legend != null)
            {
                var banded = BuildLegend(title);
                if (banded is { Overlay: false } && OuterPlot(banded) != outer)
                {
                    defs.Length = defsBefore;
                    dataLabels.Length = labelsBefore;
                    outer = OuterPlot(banded);
                    threeD = Chart3D(model.Groups, outer) ?? threeD;
                    banded = BuildLegend(title);
                }
                legend = banded;
            }
            body.Append(Grounded(threeD, solidGround ?? PlotBox(outer, square: false)));
        }
        if (Mixed && axisGroups.Count + radars.Count + pies.Count > 0)
        {
            if (pies.Count > 0)
                outer = WithPies(outer);
            if (axisGroups.Count == 0)
                body.Append(Rounds(outer));
            (radars, pies) = ([], []);
        }
        if (axisGroups.Count > 0)
            body.Append(AxisChart(axisGroups, outer, legend, title));
        if (radars.Count > 0)
            body.Append(Radar(radars, outer));
        // A pie of pie or bar of pie lays its two plots out across the whole plot area.
        if (exPlot != null)
            body.Append(exPlot(PlotBox(outer, square: ex?.Layout == "sunburst")));
        else
        {
            foreach (var pie in pies)
            {
                var drawn = Shadowed(() => Pie(pie, PlotBox(outer, square: pie.Type != "ofPieChart")));
                body.Append(Grounded(drawn, roundPlot ?? PlotBox(outer, square: false), over: false));
            }
        }

        // What reaches beyond the frame of the chart is cut there (measured in Excel, PowerPoint and Word on long numbers turned
        // upright: xlsx/print/c-steps).
        var inside = svg.Length;
        svg.Append(body);
        svg.Append(dataLabels);
        if (legend != null)
            svg.Append(DrawLegend(legend));
        if (title != null)
            svg.Append(DrawTitle(title));
        svg.Append(DrawButtons(legend));
        CutFrom(svg, inside, reach);
        Shrink(svg);
        return (defs.Length > 0 ? $"<defs>{defs}</defs>" : "") + svg;
    }

    // ---------------------------------------------------------------- parts, styles, text

    XElement? Related(string kind)
    {
        var package = slide.Presentation.Package;
        var target = package.FirstRelationship(chartPart, kind)?.Target;
        return target != null && package.Exists(target) ? slide.Presentation.Load(target).Root : null;
    }

    XElement? DefRPr(XElement? txPr)
    {
        var p = txPr?.Element(Ns.A + "p");
        var def = p?.Element(Ns.A + "pPr")?.Element(Ns.A + "defRPr");
        // An element whose letters are formatted has them closer together only where that says so, too (see KernedText).
        if (ex == null)
            return slide.Presentation is { Excel: true, OpenDocument: false } && def is { HasAttributes: true } && def.Attribute("kern") == null
                && txPr!.Name.LocalName == "txPr" && txPr.Parent?.Name.LocalName != "chartSpace" ? new XElement(def.Name, def.Attributes(), new XAttribute("kern", "0"), def.Nodes()) : def;
        if (Excel)
            return ExcelLetters(txPr);
        // Office 2016 chart elements often put explicit text formatting (size, font, fill) on a:endParaRPr beside an
        // empty a:defRPr (measured: libreoffice/chart2/funnel-pp1 legend at 11.97 pt Calibri).
        if (def is { HasAttributes: false, HasElements: false } or null)
            return p?.Element(Ns.A + "endParaRPr") ?? def;
        return def;
    }

    /// <summary>The chart style part's entry for an element (cs:title, cs:legend …) as a defRPr layer.</summary>
    XElement? StyleLayer(string element)
    {
        var entry = chartStyle?.Element(Ns.Cs + element);
        if (entry == null)
            return null;
        var layer = new XElement(Ns.A + "defRPr", entry.Element(Ns.Cs + "defRPr")?.Attributes());
        if (entry.Element(Ns.Cs + "fontRef") is { } fontRef)
        {
            // Letters in the color of a place among the series say so in their own properties; here only a color of the theme is read.
            if (fontRef.Elements().FirstOrDefault() is { } color && color.Name.Namespace == Ns.A)
                layer.Add(new XElement(Ns.A + "solidFill", color));
            if (fontRef.Str("idx") is "minor" or "major")
                layer.Add(new XElement(Ns.A + "latin", new XAttribute("typeface", fontRef.Str("idx") == "major" ? "+mj-lt" : "+mn-lt")));
        }
        return layer;
    }

    /// <summary>
    /// The layers of a chart element's text: its own, the chart's txPr, the defaults (the Office 2007 style's); Office 2016
    /// charts put their style part's before the chart's (measured: a chart-wide size does not change their text).
    /// </summary>
    List<XElement?> Layers(XElement? own, string styleElement, XElement defaults)
    {
        // Excel's take none of the chart's, and no title is bold by itself.
        if (Excel)
            return [own, StyleLayer(styleElement), new XElement(defaults.Name, defaults.Attribute("sz"))];
        var chart = DefRPr(model.ChartSpace.Element(Ns.C + "txPr"));
        return ex != null ? [own, StyleLayer(styleElement), chart, defaults] : slide.Presentation is { Excel: true, OpenDocument: false } ? [own, chart, defaults, KernedText] : [own, chart, defaults];
    }

    /// <summary>
    /// What Excel's charts have where nothing says more: letters of 12 pt and more stand closer together where their font has it so (measured in its PDF files:
    /// xlsx/print/c-chartstyles-old, c-titles, c-longtexts, c-axissides). Not those of an element that is formatted without saying it (c-chartstyles), nor those of a
    /// text of its own of which nothing is said, nor the names around a net (c-nets), whatever is said of them.
    /// </summary>
    static readonly XElement KernedText = new(Ns.A + "defRPr", new XAttribute("kern", "1200"));

    /// <summary>Text style of a chart element: its own txPr, the chart's txPr, the style part, then 10 pt defaults.</summary>
    /// <remarks>
    /// All three programs measure the texts of charts by the font's own advances (measured on names of 1,500 narrow letters in
    /// legends of 8 to 24 pt: xlsx/print/c-longlegends).
    /// </remarks>
    TextStyle Style(XElement? txPr, string styleElement, double defaultSize = 10) =>
        text.ChartStyle(Layers(DefRPr(txPr), styleElement, legacy != null
            ? LegacyText(styleElement, defaultSize)
            : new XElement(Ns.A + "defRPr", new XAttribute("sz", (int)(defaultSize * 100))))) with { Unrounded = true };

    static double Width(string value, TextStyle style) => style.Width(value, style.Kerning);

    // The labels of axes, the entries of legends and the cells of tables are set by the cell of their letters: the ascent and the descent
    // of their font without the gap between lines some of them ask for. Everything that follows from it was measured in 24 fonts, those
    // with such a gap like Arial and those of East Asia among them, and is the same in all three programs (xlsx/print/c-chartfonts).

    /// <summary>How high the cell of a line of letters is, and how much of it lies above and below their baseline.</summary>
    static double LineHeight(TextStyle style) => Ascent(style) + Descent(style);

    static double Ascent(TextStyle style) => (style.Font.Data.Ascent + style.Font.Data.LineGap) * style.Size;

    static double Descent(TextStyle style) => style.Font.Data.Descent * style.Size;

    /// <summary>From one line of a label to the next: with the gap between lines.</summary>
    static double LineStep(TextStyle style)
    {
        var (ascent, descent, gap) = style.Font.Data.Hhea;
        return style.Font.Data.Typo is { Use: true } ? LineHeight(style) : Math.Max(LineHeight(style), (ascent + descent + gap) * style.Size);
    }

    /// <summary>How high a label of so many lines is.</summary>
    static double LabelHeight(TextStyle style, int lines) => LineHeight(style) + (lines - 1) * LineStep(style);

    /// <summary>How many lines a label has room for.</summary>
    static double LabelRows(TextStyle style, double high) => Math.Floor((high + LineStep(style) - LineHeight(style)) / LineStep(style) + 1e-9);

    /// <summary>
    /// How far labels stand from an axis they are above or below, and from one they are beside: two thirds of their ascent, and a third of
    /// it and half a line.
    /// </summary>
    static double NameGap(TextStyle style) => Ascent(style) * 2 / 3;
    static double NumberGap(TextStyle style) => Ascent(style) / 3 + LineHeight(style) / 2;

    /// <summary>
    /// How much higher than in the middle a label's letters stand beside its place: a quarter of what their cell is higher than their size,
    /// and twice as much above its place.
    /// </summary>
    static double LabelRise(TextStyle style) => (LineHeight(style) - style.Size) / 4;

    /// <summary>Baseline of a single-line label beside a place at the height <paramref name="center"/>.</summary>
    static double CenteredBaseline(TextStyle style, double center) => MiddleBaseline(style, center) - LabelRise(style);

    /// <summary>The baseline of letters whose cell has its middle at <paramref name="center"/>: those of turned labels, of the numbers in a net and of labels of bodies in space.</summary>
    static double MiddleBaseline(TextStyle style, double center) => center + (Ascent(style) - Descent(style)) / 2;

    /// <summary>
    /// How high a line is in a box, that of a title or of a label at a point, and how much of it lies above its baseline: as in the text of a
    /// document.
    /// </summary>
    static double BoxedLine(TextStyle style)
    {
        var (above, below) = WordFonts.LineMetrics(style.Font.Data, style.Size);
        return above + below;
    }

    static double BoxedAscent(TextStyle style) => WordFonts.LineMetrics(style.Font.Data, style.Size).Above;

    // ---------------------------------------------------------------- pixel output

    static string Px(double points) => Units.Css(points * PxPerPt);

    /// <summary>
    /// Rounds an x coordinate (points) to the pixels of the slide, then onto the device's as PowerPoint samples them
    /// (PixelGrid.SampledX); returns pixels.
    /// </summary>
    double SnapX(double points) => slide.Presentation.Pixels.SampledX(Whole(originX + points * PxPerPt)) - originX;

    double SnapY(double points) => slide.Presentation.Pixels.SampledY(Whole(originY + points * PxPerPt)) - originY;

    /// <summary>The device's pixels to a CSS pixel that lines and boxes are put on: those of a window that shows the chart larger or smaller (PresentationContext.Screen).</summary>
    double Dots => slide.Presentation.Screen is > 0 and var dots ? dots : 1;

    /// <summary>Rounds a place to the device's pixels (all in CSS pixels).</summary>
    double Whole(double pixels) => Math.Round(pixels * Dots) / Dots;

    /// <summary>How many of the device's pixels an outline is wide, in CSS pixels: at least one.</summary>
    double WholeWidth(double emu) => Math.Max(1, Math.Round(Units.ToPx(emu) * Dots)) / Dots;

    /// <summary>
    /// PowerPoint draws chart lines with their vertices on the pixel grid: lines of odd pixel width centered in a
    /// pixel, even widths on pixel edges (a 3 px line at y = 472.07 covers rows 471 to 473). Returns points.
    /// </summary>
    /// <param name="rounded">Whether a line of odd width lies in the pixel after the boundary the vertex rounds to, as a
    /// shape's outline does (the chart area's, see PixelOutline), rather than in the pixel the vertex falls in.</param>
    (double X, double Y) SnapPoint((double X, double Y) p, Outline? outline, bool rounded = false)
    {
        // Word prints its charts' lines at their exact places (GridLine).
        if (slide.Presentation.Exact)
            return p;
        var (width, dots) = (WholeWidth(outline?.WidthEmu ?? 9525), Dots);
        double Snap(double v, double origin) =>
            (Math.Round(width * dots) % 2 == 1 ? Math.Floor((origin + v * PxPerPt) * dots + (rounded ? 0.5 : 0)) + 0.5 : Math.Round((origin + v * PxPerPt) * dots)) / dots - origin;
        var pixels = slide.Presentation.Pixels;
        return ((pixels.SampledX(originX + Snap(p.X, originX), width) - originX) / PxPerPt, (pixels.SampledY(originY + Snap(p.Y, originY), width) - originY) / PxPerPt);
    }

    /// <summary>
    /// A bar's box as Word sets it: its edges on the 600 dpi grid of the page, its base unmoved where it stands on the
    /// axis at <paramref name="baseAt"/> (found by an agent in Word's PDF of LibreOffice's extras-layout/tdf138773: bars
    /// from 102.72 to 108.6 pt and up to 696.84, 5.88 and 6.0 pt wide, standing on the axis at 227.19 pt).
    /// </summary>
    Box OnWordGrid(Box box, bool horizontal, double baseAt, bool onAxis)
    {
        var (ox, oy) = (originX / PxPerPt, originY / PxPerPt);
        double X(double x) => Math.Round((ox + x) / WordDot) * WordDot - ox;
        double Y(double y) => Math.Round((oy + y) / WordDot) * WordDot - oy;
        double x0 = X(box.X), x1 = X(box.Right), y0 = Y(box.Y), y1 = Y(box.Bottom);
        if (onAxis && horizontal)
            (x0, x1) = Math.Abs(box.X - baseAt) < 1e-6 ? (box.X, x1) : (x0, box.Right);
        else if (onAxis)
            (y0, y1) = Math.Abs(box.Bottom - baseAt) < 1e-6 ? (y0, box.Bottom) : (box.Y, y1);
        return new Box(x0, y0, Math.Max(0, x1 - x0), Math.Max(0, y1 - y0));
    }

    /// <summary>A dot of Word's 600 dpi device, in points.</summary>
    const double WordDot = 72.0 / 600;

    /// <summary>
    /// A bar (a column, an up/down bar, the bar of a bar of pie) as PowerPoint draws it: its fill to its edges rounded
    /// to the nearest pixel (Rect), its outline in whole pixels through its corners put on the pixel grid as the
    /// vertices of its lines are (SnapPoint), a 1 px outline so in the pixel each edge falls in (measured with POI's
    /// aascu.org_workarea_downloadasset.aspx_id=5864: on slide 7 all 99 edges of 33 bars with 1 pt outlines, where
    /// rounding misses 29 bars, on slide 11 the 56 edges of 28 bars without one rounded; generated/charts-more, slide
    /// 2: the up/down bars' 0.75 pt outlines; local/legacy-*-column: the outlines of the Office 2007 styles 9 to 16 and
    /// 33 to 40; LibreOffice's sd/tdf149985: an outlined series a pixel further left than the series stacked on it).
    /// Office 2016 charts (histograms) are left as they were: their white outlines between the bars miss a pixel with
    /// this rule too.
    /// </summary>
    string Bar(Box box, Fill fill, Outline? outline)
    {
        if (slide.Presentation.Exact || ex != null || outline is not { Visible: true })
            return Rect(box, fill, outline, snap: true);
        return (fill is NoFill ? "" : Rect(box, fill, null, snap: true)) + OutlineOnPixels(box, outline);
    }

    /// <summary>
    /// Where PowerPoint draws a chart rectangle's outline of whole pixels: in the pixel each edge falls in, as its lines
    /// (Within: bars and the plot area, see Bar), or from the pixel boundary each edge rounds to, as a shape's outline
    /// (Rounded: the chart area, measured with LibreOffice's chart2/PieChartWithAutomaticLayout_SizeAndPosition: nine
    /// charts' 1 pt outlines in the pixel after the boundary every edge rounds to, 36 of 36 edges, where the pixel the
    /// edge falls in holds 21; POI's chart-picture-bg and chart-texture-bg, 2.25 pt in 3 px from the pixel before that
    /// boundary; generated/charts-details, 3 pt in 4 px about it).
    /// </summary>
    enum PixelOutline { None, Within, Rounded }

    /// <summary>The outline of a rectangle as PowerPoint draws a bar's (see Bar), or a shape's (<paramref name="rounded"/>).</summary>
    string OutlineOnPixels(Box box, Outline outline, bool rounded = false)
    {
        var width = WholeWidth(outline.WidthEmu);
        var (a, b) = (SnapPoint((box.X, box.Y), outline, rounded), SnapPoint((box.Right, box.Bottom), outline, rounded));
        var (x, y, w, h) = (a.X * PxPerPt, a.Y * PxPerPt, (b.X - a.X) * PxPerPt, (b.Y - a.Y) * PxPerPt);
        return box.W > 0 && box.H > 0 && w > 0 && h > 0
            ? $"<rect x=\"{Units.Css(x)}\" y=\"{Units.Css(y)}\" width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\" fill=\"none\"{paint.Stroke(outline, w, h, defs, drawnWidth: width)}/>"
            : "";
    }

    /// <param name="nudge">Pixels added after snapping: ½ puts a 1 px outline on whole pixels.</param>
    /// <param name="over">The room a gradient runs over where that is not the box.</param>
    string Rect(Box box, Fill fill, Outline? outline, bool snap, double radius = 0, double nudge = 0, bool area = false, Box? over = null)
    {
        double x0, y0, x1, y1;
        if (snap)
        {
            (x0, x1) = (SnapX(box.X) + nudge, SnapX(box.Right) + nudge);
            (y0, y1) = (SnapY(box.Y) + nudge, SnapY(box.Bottom) + nudge);
        }
        else
        {
            (x0, y0, x1, y1) = (box.X * PxPerPt, box.Y * PxPerPt, box.Right * PxPerPt, box.Bottom * PxPerPt);
        }
        var w = x1 - x0;
        var h = y1 - y0;
        if (w <= 0 || h <= 0)
            return "";
        var fillAttributes = fill is not GradientFill ? paint.Fill(fill, w, h, defs)
            : over is { } room ? paint.Fill(fill, room.W * PxPerPt, room.H * PxPerPt, defs, offset: (room.X * PxPerPt, room.Y * PxPerPt)) : paint.Fill(fill, w, h, defs, offset: (x0, y0));
        var stroke = paint.Stroke(outline, w, h, defs);
        var corners = radius > 0 ? $" rx=\"{Units.Css(Math.Min(radius * PxPerPt, Math.Min(w, h) / 2))}\"" : "";
        // Picture patterns start at the shape's own origin: the rectangle is drawn there and moved into place.
        if (fill is PictureFill)
            return $"<rect transform=\"translate({Units.Css(x0)} {Units.Css(y0)})\" width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"{corners}{fillAttributes}{stroke}/>";
        // An area's dashed outline begins at the bottom left corner and runs right, up, left and down, as Office writes
        // the rectangle (measured with Word's PDF of LibreOffice's extras-ooxmlexport/Chart_Plot_BorderLine_Style: the
        // plot area's dashes from its bottom left corner, 77.5 → 99.6 %); bars' outlines not (Chart_BorderLine_Style:
        // 94.5 → 79.2 % so).
        if (area && outline is { Visible: true } && outline.Dash is not ("solid" or "") && radius <= 0)
            return $"<path d=\"M{Units.Css(x0)} {Units.Css(y1)}H{Units.Css(x1)}V{Units.Css(y0)}H{Units.Css(x0)}Z\"{fillAttributes}{stroke}/>";
        return $"<rect x=\"{Units.Css(x0)}\" y=\"{Units.Css(y0)}\" width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\"{corners}{fillAttributes}{stroke}/>";
    }

    /// <summary>
    /// Fill attributes of a shape within the given bounds (points): a gradient spans the shape's own box, as PowerPoint
    /// shades every bar, slice, area, bubble and marker by itself.
    /// </summary>
    string FillOver(Fill fill, (double X, double Y, double W, double H) bounds) =>
        fill is GradientFill
            ? paint.Fill(fill, bounds.W * PxPerPt, bounds.H * PxPerPt, defs, offset: (bounds.X * PxPerPt, bounds.Y * PxPerPt))
            : paint.Fill(fill, bounds.W * PxPerPt, bounds.H * PxPerPt, defs);

    /// <summary>The same of a line: a gradient runs over the bounds of what it goes along.</summary>
    string StrokeOver(Outline? outline, (double X, double Y, double W, double H) bounds) =>
        outline?.Fill is GradientFill
            ? paint.Stroke(outline, bounds.W * PxPerPt, bounds.H * PxPerPt, defs, offset: (bounds.X * PxPerPt, bounds.Y * PxPerPt))
            : paint.Stroke(outline, 0, 0, defs);

    static (double X, double Y, double W, double H) Bounds(IEnumerable<(double X, double Y)> points)
    {
        double x0 = double.PositiveInfinity, y0 = double.PositiveInfinity, x1 = double.NegativeInfinity, y1 = double.NegativeInfinity;
        foreach (var (x, y) in points)
        {
            (x0, y0, x1, y1) = (Math.Min(x0, x), Math.Min(y0, y), Math.Max(x1, x), Math.Max(y1, y));
        }
        return double.IsInfinity(x0) ? default : (x0, y0, x1 - x0, y1 - y0);
    }

    /// <summary>The box of a pie or doughnut slice (see <see cref="Slice"/>): its corners and the circle's extremes it spans.</summary>
    /// <summary>A slice in its fill and outline, gradients over its own bounds.</summary>
    string SlicePath(Fill fill, Outline? outline, double cx, double cy, double r, double inner, double start, double sweep)
    {
        var bounds = SliceBounds(cx, cy, r, inner, start, sweep);
        return $"<path d=\"{Slice(cx, cy, r, inner, start, sweep)}\"{FillOver(fill, bounds)}{StrokeOver(outline, bounds)}/>";
    }

    static (double X, double Y, double W, double H) SliceBounds(double cx, double cy, double r, double inner, double start, double sweep)
    {
        if (sweep >= 359.999)
            return (cx - r, cy - r, 2 * r, 2 * r);
        (double X, double Y) Point(double radius, double degrees) =>
            (cx + Math.Sin(degrees * Math.PI / 180) * radius, cy - Math.Cos(degrees * Math.PI / 180) * radius);
        var points = new List<(double X, double Y)> { Point(r, start), Point(r, start + sweep), inner > 0 ? Point(inner, start) : (cx, cy) };
        if (inner > 0)
            points.Add(Point(inner, start + sweep));
        for (var quadrant = Math.Ceiling(start / 90) * 90; quadrant < start + sweep; quadrant += 90)
            points.Add(Point(r, quadrant));
        return Bounds(points);
    }

    /// <summary>A fill of the chart part: picture fills find their image among the chart's own relationships.</summary>
    Fill ReadFill(XElement fill) => FillReader.Read(fill, colors, slide.Images(chartPart), slide.ImageSizes(chartPart)) is var read && paint.Lit && read is GradientFill gradient
        ? gradient with { Lit = true } : read;

    /// <summary>
    /// Fill and outline of an element's c:spPr as a rectangle (chart area, plot area, legend, title), over a default fill
    /// and line (the style's).
    /// </summary>
    /// <param name="pixelOutline">Where a solid outline lies on PowerPoint's pixels (see PixelOutline): the plot area's
    /// as a bar's (measured with POI's aascu.org_workarea_downloadasset.aspx_id=5864, slide 7: the plot area's 1 pt
    /// outline on the rows 83 and 616 its top and bottom at 83.72 and 616.61 px fall in, the columns of 47.21 and
    /// 939.24), the chart area's as a shape's.</param>
    string Area(XElement? spPr, Box box, bool snap, double radius = 0, Fill? defaultFill = null, List<(XElement, ColorContext)>? defaultLine = null,
        PixelOutline pixelOutline = PixelOutline.None, bool filled = true, bool lined = true)
    {
        var fill = !filled ? Fill.None : FillReader.FindFill(spPr) is { } f ? ReadFill(f) : defaultFill ?? Fill.None;
        var layers = new List<(XElement, ColorContext)>(defaultLine ?? []);
        if (spPr?.Element(Ns.A + "ln") is { } ln)
            layers.Add((ln, colors));
        var outline = layers.Count > 0 && lined ? OutlineReader.Merge(layers) : null;
        if (fill is NoFill && outline is not { Visible: true })
            return "";
        var drawn = pixelOutline != PixelOutline.None && outline is { Visible: true, Dash: "solid" or "" } && radius <= 0 && !slide.Presentation.Exact && ex == null
            ? (fill is NoFill ? "" : Rect(box, fill, null, snap, area: true)) + OutlineOnPixels(box, outline, pixelOutline == PixelOutline.Rounded)
            : Rect(box, fill, outline, snap, radius, area: true);
        // An outline drawn after the rest casts nothing over it.
        return filled || FillReader.FindFill(spPr) is null or { Name.LocalName: "noFill" } ? Effected(spPr, drawn, box) : drawn;
    }

    /// <summary>
    /// A horizontal or vertical line of the plot area, snapped like PowerPoint draws thin lines; Word's are strokes at
    /// their exact places, which its PDF keeps (scratch/triage/2026-10-14_agents/charts: powertools/CU005's 0.5 pt
    /// gridlines, two antialiased rows where ours were one crisp one).
    /// </summary>
    string GridLine(Outline? outline, double x1, double y1, double x2, double y2)
    {
        if (slide.Presentation.Exact)
            return outline is { Visible: true } ? $"<path d=\"M{Px(x1)} {Px(y1)}L{Px(x2)} {Px(y2)}\" fill=\"none\"{StrokeOver(outline, Bounds([(x1, y1), (x2, y2)]))}/>" : "";
        if (outline is not { Visible: true } || outline.Fill is not SolidFill solid)
            return outline is { Visible: true } ? $"<path d=\"M{Px(x1)} {Px(y1)}L{Px(x2)} {Px(y2)}\" fill=\"none\"{StrokeOver(outline, Bounds([(x1, y1), (x2, y2)]))}/>" : "";
        var thickness = WholeWidth(outline.WidthEmu);
        if (outline.Dash != "solid")
        {
            // Dashed lines keep their dashes: a stroke along the snapped center line, as wide as the snapped line, from
            // a whole pixel, so that the dashes (whole multiples of the width) end on pixel edges like PowerPoint's.
            var line = outline with { WidthEmu = thickness * 9525 };
            if (Math.Abs(y1 - y2) < 1e-9)
            {
                var center = slide.Presentation.Pixels.SampledY(Whole(originY + y1 * PxPerPt - thickness / 2)) - originY + thickness / 2;
                return $"<path d=\"M{Units.Css(SnapX(x1))} {Units.Css(center)}H{Px(x2)}\" fill=\"none\"{paint.Stroke(line, 0, 0, defs)}/>";
            }
            var middle = slide.Presentation.Pixels.SampledX(Whole(originX + x1 * PxPerPt - thickness / 2)) - originX + thickness / 2;
            return $"<path d=\"M{Units.Css(middle)} {Units.Css(SnapY(y1))}V{Px(y2)}\" fill=\"none\"{paint.Stroke(line, 0, 0, defs)}/>";
        }
        var color = solid.Color.A < 0.999 ? $" fill=\"{solid.Color.ToHex()}\" fill-opacity=\"{Units.Css4(solid.Color.A)}\"" : $" fill=\"{solid.Color.ToHex()}\"";
        if (Math.Abs(y1 - y2) < 1e-9)
        {
            var y = slide.Presentation.Pixels.SampledY(Whole(originY + y1 * PxPerPt - thickness / 2)) - originY;
            return $"<rect x=\"{Px(Math.Min(x1, x2))}\" y=\"{Units.Css(y)}\" width=\"{Px(Math.Abs(x2 - x1))}\" height=\"{Units.Css(thickness)}\"{color}/>";
        }
        var x = slide.Presentation.Pixels.SampledX(Whole(originX + x1 * PxPerPt - thickness / 2)) - originX;
        return $"<rect x=\"{Units.Css(x)}\" y=\"{Px(Math.Min(y1, y2))}\" width=\"{Units.Css(thickness)}\" height=\"{Px(Math.Abs(y2 - y1))}\"{color}/>";
    }

    // ---------------------------------------------------------------- title

    /// <summary>What the title says where it has no text of its own: the name of the only series, or Office's words; null for a chart without a title.</summary>
    string? TitleWords()
    {
        var element = model.Title;
        // The only series names the chart, and so does the first of a pie of several, which shows none of the others (measured in
        // Excel with six kinds of pies, made and opened; rings and all other kinds have no title then).
        var isNamed = model.AllSeries.Count() == 1 || model.Groups is [{ IsPie: true, Type: not "doughnutChart" }] && model.AllSeries.Any();
        var single = isNamed && model.AllSeries.First() is { IsNamed: true } only ? only : null;
        if (element == null && (model.AutoTitleDeleted || single == null || string.IsNullOrEmpty(single.Name)))
            return null;
        // A single series names the chart; one without a name leaves the default title (scratch/triage/
        // 2026-10-14_agents AA-2: docx/external/libreoffice/extras-ooxmlexport/chart-size, Word "Diagrammtitel").
        var named = element == null || isNamed ? single?.Name : null;
        // The cell that names it may be empty: then Excel leaves the room of the title empty.
        if (slide.Presentation.Excel && named == "" && element?.Element(Ns.C + "tx") == null)
            return "";
        return element?.Element(Ns.C + "tx")?.Element(Ns.C + "strRef")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value
            ?? (string.IsNullOrEmpty(named) ? null : named)
            ?? (culture.TwoLetterISOLanguageName == "de" ? "Diagrammtitel" : "Chart Title");
    }

    /// <summary>
    /// The layers of the title's letters under its own. Without a size of its own a title has 1.2 times that of the chart where it has one
    /// (measured: 16.8 pt with 14 pt), else 18 pt where Office 2010 marked the chart with a style or Office 2007 saved it, and the 10 pt of
    /// a chart in the files of others (measured in all three programs: xlsx/print/c-titles).
    /// </summary>
    List<XElement?> TitleLayers(XElement? own)
    {
        var layers = Layers(own, "title", legacy != null
            ? LegacyText("title", legacy.Plain ? 10 : 18)
            : new XElement(Ns.A + "defRPr", new XAttribute("sz", "1400"), new XAttribute("b", "1")));
        if (legacy != null && model.Title == null && chartStyle != null && (!slide.Presentation.Word || model.ChartSpace.Element(Ns.C + "pivotSource") != null))
        {
            // A title PowerPoint makes up from the series' name (no c:title) takes the style part's look (measured:
            // generated/charts, 18.62 pt regular in tx1 at 65 %), unlike a c:title without formatting of its own, and
            // unlike those of Word and Excel; in Excel those of charts of pivot tables do, too (xlsx/print/k-pivots).
            layers.Insert(2, StyleLayer("title"));
        }
        else if (legacy != null && DefRPr(model.ChartSpace.Element(Ns.C + "txPr")).Int("sz") is { } chartSize)
            layers.Insert(1, new XElement(Ns.A + "defRPr", new XAttribute("sz", ((int)Math.Round(chartSize * 1.2)).ToString(CultureInfo.InvariantCulture))));
        return layers;
    }

    TitleLayout? BuildTitle()
    {
        var element = model.Title;
        if (TitleWords() is not { } value)
            return null;
        var txPr = element?.Element(Ns.C + "txPr");
        List<XElement?> Under(XElement? own) => TitleLayers(own);
        // Office 2016 charts give their title the chart's width less its margins (measured: 115 pt in a 130 pt chart).
        var rich = element?.Element(Ns.C + "tx")?.Element(Ns.C + "rich");
        // The titles of the newer kinds are not turned, and may be as high as they are.
        var block = ex == null ? OwnBlock(rich, value, txPr, Under, 0, TitleWide * width, TitleHigh * height)
            : Boxed(null, 0, width - 2 * ExMargin + 2 * TitlePaddingX, double.PositiveInfinity, [], (room, wrap) => rich != null ? OwnText(rich, txPr, Under, room, wrap)
                : (text.ChartRich(Words(value), Under(DefRPr(txPr)), room, wrap), text.ChartStyle(Under(DefRPr(txPr)))));
        var (w, h) = block.Bounds;
        var exTop = (Excel ? ExcelTitleTop : ExTitleTop) - TitlePaddingY;
        // One in a single line that is too long begins where the longest one of several lines does.
        var box = new Box((beside + width - (ex == null ? Math.Min(w, TitleWide * width) : w)) / 2, ex != null ? exTop : above + EdgeGap, w, h);
        if (ex?.Title is { } exTitle)
        {
            var titlePos = (string?)exTitle.Attribute("pos") ?? "t";
            var titleAlign = (string?)exTitle.Attribute("align") ?? "ctr";
            var tx = titlePos switch
            {
                "l" => ExMargin,
                "r" => width - ExMargin - w,
                _ => titleAlign switch
                {
                    "min" => ExMargin,
                    "max" => width - ExMargin - w,
                    _ => (width - w) / 2,
                },
            };
            var ty = titlePos switch
            {
                "b" => height - ExMargin - h,
                "l" or "r" => titleAlign switch
                {
                    "min" => exTop,
                    "max" => height - ExMargin - h,
                    _ => (height - h) / 2,
                },
                _ => exTop,
            };
            if (exTitle.Element(ChartExModel.Cx + "offset") is { } off)
            {
                if (double.TryParse((string?)off.Attribute("left"), NumberStyles.Float, CultureInfo.InvariantCulture, out var ox))
                    tx += ox * width;
                if (double.TryParse((string?)off.Attribute("top"), NumberStyles.Float, CultureInfo.InvariantCulture, out var oy))
                    ty += oy * height;
            }
            box = new Box(tx, ty, w, h);
        }
        var manual = ManualPosition(element, w, h);
        // A manually placed title stands where its layout says, but the plot and the legend are laid out below the
        // automatic title unless it overlays them (Word: scratch/triage/2026-10-14_agents/charts: libreoffice/
        // extras-ooxmlexport/tdf134235 plot top 11 pt below the automatic box, powertools/CU007, CU012; PowerPoint:
        // local/pielay-*, tdf122765's plot the same with its title moved or not).
        return new TitleLayout
        {
            Text = block,
            Box = manual ?? box,
            // A title without c:overlay lies over the plot, as with val 1 (measured with scratch/WordProbes/probe_charttitle.py:
            // fdo78474's pie centred in the whole chart, below the title with c:overlay val 0).
            Overlay = element != null && model.Says(element, "overlay"),
            SpPr = element?.Element(Ns.C + "spPr"),
            // One that is higher than it may be, in one line or because it runs over, runs over the plot.
            Room = manual != null || ex == null && h > TitleHigh * height ? box with { H = ex == null ? Math.Min(h, TitleHigh * height) : h } : null,
        };
    }

    /// <summary>
    /// How far a line's own alignment moved its runs (a:pPr algn of rich text, centered within the width it was laid
    /// out in): the chart centers its lines itself (measured: LibreOffice's funnel-pp1, a centered title stays in the
    /// middle of the chart).
    /// </summary>
    static double Aligned(LaidOutLine line) => line.Runs.Count > 0 ? line.Runs.Min(r => r.X) - line.Start : 0;

    string DrawTitle(TitleLayout title) =>
        Mark(ChartPartKind.Title, Draw(title.Text, title.Box.X + title.Box.W / 2, title.Box.Y + title.Box.H / 2, title.SpPr), title.Box);

    // ---------------------------------------------------------------- data labels

    /// <summary>
    /// What a data label shows and where (c:dLbl of the point, else c:dLbls of the series, else of the group): its parts,
    /// separator, position and text, the widest its lines may be, the key of the legend (c:showLegendKey), the point
    /// label's manual position (c:layout/c:manualLayout) and the look of the line that leads to it then; a point
    /// label's own text (c:tx) replaces the parts, a cell range's text (c15:datalabelsRange) leads them.
    /// </summary>
    sealed record LabelSpec(bool Value, bool Category, bool Series, bool Percent, bool BubbleSize, string Separator, string? Position,
        string? FormatCode, TextStyle Style, XElement? SpPr, (double L, double T, double R, double B) Insets, double MaxWidth,
        LegendEntry? Key, ManualOffset? Manual, Outline? Leader, string? Text = null, string? RangeText = null, int Ser = -1, int Pt = -1)
    {
        /// <summary>A text with letters of several looks, or with its letters stacked, laid out like a title; else null.</summary>
        public TextBlock? Block { get; init; }

        /// <summary>How its text stands in its box (a:bodyPr), and by how many degrees that turns it clockwise.</summary>
        public XElement? Body { get; init; }
        public double Turn { get; init; }

        /// <summary>How high its lines may be together, and whether an ellipsis tells that there are more.</summary>
        public double MaxHeight { get; init; } = double.PositiveInfinity;
        public bool Clips { get; init; }

        /// <summary>To which side its lines are aligned, null for the middle.</summary>
        public string? Side { get; init; }

        /// <summary>The size somebody gave its box, else null.</summary>
        public (double W, double H)? Given { get; init; }

        /// <summary>The shape it has (a:prstGeom or a:custGeom), null for a plain box (see <see cref="Shaped"/>).</summary>
        public XElement? Form { get; init; }
    }

    /// <summary>The lines of a data label. Those of one cut short end in an ellipsis, which hangs over its box.</summary>
    sealed record LabelLines(IReadOnlyList<string> Lines, bool Cut = false)
    {
        /// <summary>The label in its box where it has more than lines of one look (see <see cref="LabelSpec.Block"/>).</summary>
        public TextBlock? Block { get; init; }
    }

    /// <summary>A label's manual position: offsets from its automatic place in fractions of the chart, or edge positions.</summary>
    sealed record ManualOffset(double? X, double? Y, bool EdgeX, bool EdgeY);

    LabelSpec? DataLabel(ChartGroup group, ChartSeries series, int point)
    {
        var seriesLabels = series.Labels.All;
        var pointLabel = series.Labels.Own.GetValueOrDefault(point);
        var layers = new[] { pointLabel, seriesLabels, group.Element.Element(Ns.C + "dLbls") }.Where(l => l != null).Cast<XElement>().ToList();
        if (layers.Count == 0 || model.Says(layers[0], "delete", missing: false))
            return null;
        // What it shows is told in one place: a label of its own takes nothing of that from its series.
        bool Show(string name) => model.Says(layers[0], name);
        var spec = (Value: Show("showVal"), Category: Show("showCatName"), Series: Show("showSerName"), Percent: group.IsPie && Show("showPercent"),
            Bubble: group.IsBubble && Show("showBubbleSize"));
        XElement? Child(string name) => layers.Select(l => l.Element(Ns.C + name)).FirstOrDefault(e => e != null);
        var numFmt = Child("numFmt");
        var formatCode = numFmt?.Bool("sourceLinked") == true ? null : numFmt.Str("formatCode");
        // Text from a range of cells (c15:datalabelsRange, shown by c15:showDataLabelsRange; the cache holds every
        // point's text).
        var rangeShown = layers.Select(l => l.Element(Ns.C + "extLst")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "showDataLabelsRange"))
            .FirstOrDefault(e => e != null) is { } range && range.Attribute("val")?.Value is not ("0" or "false");
        var rangeCache = series.LabelTexts.GetValueOrDefault(point.ToString(CultureInfo.InvariantCulture));
        var rangeText = rangeShown ? rangeCache : null;
        // The point label's own text: rich text whose fields show the point's current values, or a cell's text.
        string? own = null;
        XElement? rich = null;
        if (pointLabel?.Element(Ns.C + "tx") is { } tx)
        {
            if ((rich = tx.Element(Ns.C + "rich")) != null)
            {
                rich = FieldsFilled(rich, group, series, point, formatCode, rangeCache);
                own = string.Join("\n", rich.Elements(Ns.A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName switch
                {
                    "r" or "fld" => e.Element(Ns.A + "t")?.Value ?? "",
                    "br" => "\n",
                    _ => "",
                }))));
            }
            else if (tx.Element(Ns.C + "strRef")?.Element(Ns.C + "strCache") is { } cache)
                own = string.Concat(cache.Elements(Ns.C + "pt").Select(pt => pt.Element(Ns.C + "v")?.Value));
        }
        if (own == null && rangeText == null && !spec.Value && !spec.Category && !spec.Series && !spec.Percent && !spec.Bubble)
            return null;

        // What the paragraphs of its own text say of their letters (a:pPr/a:defRPr) does not count, only what the runs do, unless the
        // label has looks of its own, be they empty: then its text is read like a title (measured in all three programs: xlsx/print/c-titles).
        var titled = rich != null && ex == null && (pointLabel?.Element(Ns.C + "spPr") ?? pointLabel?.Element(Ns.C + "txPr")) != null;
        var txPr = Child("txPr");
        var body = (titled || rich?.Descendants(Ns.A + "defRPr").Any() == true ? rich : txPr)?.Element(Ns.A + "bodyPr");
        double Inset(string name, long fallback) => (body.Long(name) ?? fallback) / Units.EmuPerPoint;
        // The default separator (measured with a German Office): a line break between a percentage and a name shown
        // without the value, else the list separator of the chart's language and a space ("One; 40").
        var separator = Child("separator")?.Value ?? (spec.Percent && !spec.Value ? "\n" : culture.TextInfo.ListSeparator + " ");
        var style = Style(txPr, "dataLabel");
        // The room above the text is that below it, too, whatever it says of it (measured in Excel: xlsx/print/c-turnedtexts).
        var insets = (Inset("lIns", 38100), Inset("tIns", 19050), Inset("rIns", 38100), Inset(Classic ? "tIns" : "bIns", 19050));
        // Labels wrap at a fifth of the chart's width with their insets (measured: 86 pt of text in a 460 pt chart), and end at half of its height; one that was given a size has it (c15:layout, in fractions of the chart; LibreOffice's
        // tdf146487, xlsx/print/c-turnedtexts).
        var sized = pointLabel?.Element(Ns.C + "extLst")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "layout")?.Element(Ns.C + "manualLayout");
        var (sizedW, sizedH) = (sized == null ? null : ChartModel.Number(sized, "w"), sized == null ? null : ChartModel.Number(sized, "h"));
        (double W, double H)? given = sizedW is > 0 && sizedH is > 0 ? (sizedW.Value * width, sizedH.Value * height) : null;
        var (turn, stacked) = Turned(body, 0);
        var share = sizedW is { } w and > 0 ? w : LabelMaxShare;
        var most = given ?? Within(share * width, LabelMaxHeight * height, turn);
        var maxWidth = body.Str("wrap") == "none" ? double.PositiveInfinity : Math.Max(1, most.W - insets.Item1 - insets.Item3);
        ManualOffset? manual = null;
        if (pointLabel?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout") is { } layout)
            manual = new ManualOffset(ChartModel.Number(layout, "x"), ChartModel.Number(layout, "y"),
                ChartModel.Val(layout, "xMode") == "edge", ChartModel.Val(layout, "yMode") == "edge");
        var leader = manual == null ? null : Leader(group, layers);
        // A point label's own rich text with formatted runs keeps their formatting, laid out like a title.
        TextBlock? block = null;
        if (rich != null && (titled || stacked || rich.Descendants(Ns.A + "rPr").Any(r => r.HasAttributes || r.HasElements)))
        {
            List<XElement?> Under(XElement? said) => Layers(said, "dataLabel", legacy != null ? LegacyText("dataLabel", 10) : new XElement(Ns.A + "defRPr", new XAttribute("sz", "1000")));
            block = Boxed(body, 0, share * width, LabelMaxHeight * height, SidesOf(rich),
                (room, wrap) => titled ? OwnText(rich, null, Under, room, wrap) : (text.ChartRich(rich, Under(DefRPr(txPr)), room, wrap, paragraphs: false), style), insets, given);
            style = block.Style;
        }
        return new LabelSpec(spec.Value, spec.Category, spec.Series, spec.Percent, spec.Bubble, separator, Child("dLblPos").Str("val"),
            formatCode, style, Child("spPr"), insets, maxWidth,
            Show("showLegendKey") ? Entry(group, series, point, "") : null, manual, leader, own, string.IsNullOrEmpty(rangeText) ? null : rangeText, plotOrder.GetValueOrDefault(series), point)
        {
            Block = block, Body = body, Turn = turn, Given = given, Form = LabelForm(layers), Side = SidesOf(rich ?? txPr).FirstOrDefault(), Clips = body.Str("vertOverflow") == "clip",
            MaxHeight = body.Str("vertOverflow") == "overflow" ? double.PositiveInfinity : most.H - insets.Item2 - insets.Item4,
        };
    }

    /// <summary>
    /// A data label's own rich text with its fields (a:fld of type VALUE, YVALUE, XVALUE, CATEGORYNAME, SERIESNAME,
    /// PERCENTAGE, BUBBLESIZE, CELLRANGE) showing the point's current values like the label's parts: PowerPoint recomputes
    /// them, the saved text may be a placeholder like "[PERCENTAGE]" (measured: LibreOffice's tdf125444, tdf146756).
    /// </summary>
    XElement FieldsFilled(XElement rich, ChartGroup group, ChartSeries series, int point, string? formatCode, string? rangeText)
    {
        var fields = rich.Descendants(Ns.A + "fld").ToList();
        if (fields.Count == 0)
            return rich;
        var copy = new XElement(rich);
        var value = point >= 0 ? series.Values.ElementAtOrDefault(point) : null;
        foreach (var field in copy.Descendants(Ns.A + "fld"))
        {
            string? current = field.Str("type") switch
            {
                "VALUE" or "YVALUE" => value is { } v ? Told(v, formatCode ?? series.FormatAt(point)) : null,
                "XVALUE" => group.IsScatter && series.XValues.ElementAtOrDefault(point) is { } x
                    ? Told(x, "General")
                    : FullName(series, point),
                "CATEGORYNAME" => CategoryName(series, point),
                "SERIESNAME" => series.Name,
                "PERCENTAGE" => value is { } p ? Percent(series, point, p, series.Values.Sum(v => Math.Abs(v ?? 0)), formatCode) : null,
                "BUBBLESIZE" => group.IsBubble ? Told(BubbleSize(series, point), formatCode ?? series.SizeFormatAt(point)) : null,
                "CELLRANGE" => rangeText,
                _ => null,
            };
            if (current != null && field.Element(Ns.A + "t") is { } t)
                t.Value = current;
        }
        return copy;
    }

    /// <summary>
    /// What a point of a pie or a ring tells as its share. Whole percents always add up to 100: while the rounded ones give
    /// more, the one that gained the most by it is told one less, and while they give less, the one that lost the most one more, the first
    /// of equal ones; other formats tell what is (measured in all three programs on 36 pies: xlsx/print/c-percents).
    /// </summary>
    string Percent(ChartSeries series, int point, double value, double total, string? formatCode)
    {
        var format = formatCode is { } own && !own.Equals("General", StringComparison.OrdinalIgnoreCase) && (Classic || own.Contains('%')) ? own : "0%";
        var share = total == 0 ? 0 : value / total;
        if (format == "0%" && total > 0 && point >= 0 && point < series.Values.Count)
            share += PercentShifts(series, total)[point] / 100.0;
        return Told(share, format);
    }

    readonly Dictionary<ChartSeries, int[]> percentShifts = [];

    /// <summary>How many percent more or less than it has each point of a pie tells (see <see cref="Percent"/>).</summary>
    int[] PercentShifts(ChartSeries series, double total)
    {
        if (percentShifts.TryGetValue(series, out var known))
            return known;
        var shares = series.Values.Select(v => Math.Abs(v ?? 0) / total * 100).ToList();
        var gained = shares.Select(p => Math.Floor(p + 0.5 + 1e-9) - p).ToList();
        var shifts = new int[shares.Count];
        for (var rest = 100 - (int)shares.Sum(p => Math.Floor(p + 0.5 + 1e-9)); rest != 0 && shifts.Length > 0; rest -= Math.Sign(rest))
        {
            var (step, taken) = (Math.Sign(rest), 0);
            for (var i = 1; i < shifts.Length; i++)
            {
                if (step * (gained[taken] - gained[i]) > 1e-9)
                    taken = i;
            }
            shifts[taken] += step;
            gained[taken] += step;
        }
        return percentShifts[series] = shifts;
    }

    /// <summary>
    /// The text of a data label in pieces a line may break after: its parts (series name, category, value, percentage,
    /// bubble size) with the separator leading every part after the first, split after spaces; a line break in the
    /// separator is a piece of its own (measured: "Ffffffffffff; 10" breaks into "Ffffffffffff" and "; 10").
    /// </summary>
    List<string> LabelPieces(LabelSpec spec, ChartSeries series, int point, double value, double total)
    {
        var parts = new List<string>();
        if (spec.Text != null) parts.Add(spec.Text);
        else if (spec.RangeText != null) parts.Add(spec.RangeText);
        if (spec.Text == null && spec.Series) parts.Add(series.Name);
        if (spec.Text == null)
        {
            if (spec.Category) parts.Add(FullName(series, point) ?? RestName(series, point) ?? CategoryName(series, point));
            if (spec.Value) parts.Add(Told(value, spec.FormatCode ?? series.FormatAt(point)));
            if (spec.Percent) parts.Add(Percent(series, point, value, total, spec.FormatCode));
            if (spec.BubbleSize) parts.Add(Told(BubbleSize(series, point), spec.FormatCode ?? series.SizeFormatAt(point)));
        }
        return [.. parts.SelectMany((part, i) => Pieces(i == 0 ? part : spec.Separator + part))];
    }

    /// <summary>A number of the chart in a number format, in the chart's language; days count as the chart's do.</summary>
    string Told(double value, string? format) => NumberFormat.Format(value, format, culture, model.Date1904);

    /// <summary>
    /// A text in pieces a line may break after: after spaces, be they some that do not break elsewhere, and after hyphens and dashes,
    /// also before a digit; a line break in it is a piece of its own (measured in Excel on 40 signs in names of a data table, a legend and labels: xlsx/print/c-formats).
    /// </summary>
    static List<string> Pieces(string text)
    {
        var pieces = new List<string>();
        var start = 0;
        for (var k = 0; k < text.Length; k++)
        {
            if (text[k] == '\n')
            {
                if (k > start) pieces.Add(text[start..k]);
                pieces.Add("\n");
                start = k + 1;
            }
            else if (text[k] is ' ' or '\u00A0' or '-' or '\u2013' or '\u2014' && (k + 1 == text.Length || text[k + 1] is not (' ' or '\u00A0')))
            {
                pieces.Add(text[start..(k + 1)]);
                start = k + 1;
            }
        }
        if (start < text.Length)
            pieces.Add(text[start..]);
        return pieces;
    }

    LabelLines LabelText(LabelSpec spec, ChartSeries series, int point, double value, double total)
    {
        var pieces = LabelPieces(spec, series, point, value, total);
        var lines = WrapLabel(pieces, spec);
        if (spec.Block != null || !Turned(spec.Body, 0).Stacked)
            return lines with { Block = spec.Block };
        var flat = Lines(WrapLabel(pieces, spec.Style, double.PositiveInfinity), spec.Style);
        return lines with { Block = Boxed(spec.Body, 0, LabelMaxShare * width, LabelMaxHeight * height, [], (_, _) => (flat, spec.Style), spec.Insets, spec.Given) };
    }

    /// <summary>
    /// Breaks label pieces into lines no wider than <paramref name="max"/>, filling each line as far as it goes; a piece
    /// wider than a line breaks between characters (measured: "Wwwwwwwwww; 1" reads "Wwwwwwwww" and "w; 1"). Lines drop
    /// their trailing spaces.
    /// </summary>
    static List<string> WrapLabel(IReadOnlyList<string> pieces, TextStyle style, double max)
    {
        var lines = new List<string>();
        var line = "";
        foreach (var piece in pieces)
        {
            if (piece == "\n")
            {
                lines.Add(line.TrimEnd());
                line = "";
                continue;
            }
            if (line.Length > 0 && Width((line + piece).TrimEnd(), style) > max)
            {
                lines.Add(line.TrimEnd());
                line = "";
            }
            line += piece;
            while (line.TrimEnd().Length > 1 && Width(line.TrimEnd(), style) > max)
            {
                var n = 1;
                while (n + 1 < line.Length && Width(line[..(n + 1)], style) <= max)
                    n++;
                lines.Add(line[..n]);
                line = line[n..];
            }
        }
        lines.Add(line.TrimEnd());
        return lines;
    }

    /// <summary>The lines of a label as far as they fit into its height; where there are more, the last ends in an ellipsis.</summary>
    static LabelLines WrapLabel(IReadOnlyList<string> pieces, LabelSpec spec)
    {
        var lines = WrapLabel(pieces, spec.Style, spec.MaxWidth);
        var most = (int)Math.Clamp((spec.MaxHeight + 0.01) / BoxedLine(spec.Style), 1, 1e6);
        if (lines.Count <= most)
            return new LabelLines(lines);
        lines = lines.GetRange(0, most);
        if (!spec.Clips)
            lines[^1] = CutShort(lines[^1], spec.Style, spec.MaxWidth);
        return new LabelLines(lines, !spec.Clips);
    }

    /// <summary>The size of the upright box around a data label turned as it is, with the room of the legend's key before it.</summary>
    static (double W, double H) LabelSize(LabelSpec spec, LabelLines label)
    {
        var (w, h) = Around(LabelBox(spec, label), spec.Turn);
        return (w + LabelKeyRoom(spec), h);
    }

    /// <summary>
    /// The room of the legend's key left of a label's box (measured in all three programs with letters of 8 to 24 pt, squares,
    /// circles, lines and markers: xlsx/print/c-keys).
    /// </summary>
    static double LabelKeyRoom(LabelSpec spec) => spec.Key is { } key ? 2 * LabelKey(key, spec.Style) + LabelKeyRest : 0;

    static double LabelKey(LegendEntry key, TextStyle style) => key.LineKey ? LegendLineKey : LegendKey * LineHeight(style);

    /// <summary>The size of a data label's box, or of the shape it has, before it is turned.</summary>
    static (double W, double H) LabelBox(LabelSpec spec, LabelLines label)
    {
        if (spec.Given is { } given)
            return given;
        var (w, h) = PlainBox(spec, label);
        if (spec.Form is not { } form)
            return (w, h);
        var shape = Shaped(form, w, h);
        return (shape.W, shape.H);
    }

    /// <summary>The size of the box around a label's text with its insets.</summary>
    static (double W, double H) PlainBox(LabelSpec spec, LabelLines label)
    {
        if (label.Block is { } block)
            return block.Box;
        var over = label.Cut ? Width(Ellipsis, spec.Style) : 0;
        var wide = Extent([.. label.Lines.Select((line, i) => (Width(line, spec.Style), i == label.Lines.Count - 1 ? over : 0, spec.Side))]);
        return (wide + spec.Insets.L + spec.Insets.R, label.Lines.Count * BoxedLine(spec.Style) + spec.Insets.T + spec.Insets.B);
    }

    /// <summary>
    /// Draws a data label the upright box around which, with its key, has its top-left corner at (x, y): the key of the legend, which
    /// stands upright outside of the label's box beside its first line, however the label is turned, then the box and the lines, in the middle unless
    /// the label says otherwise.
    /// </summary>
    /// <param name="spec">The label.</param>
    /// <param name="label">Its lines.</param>
    /// <param name="x">Its left edge.</param>
    /// <param name="y">Its top edge.</param>
    /// <param name="start">Where in the markup of the labels its line to its point begins.</param>
    /// <param name="tip">Where the tail of a label in the form of a callout points.</param>
    void DrawLabel(LabelSpec spec, LabelLines label, double x, double y, int start = -1, (double X, double Y)? tip = null)
    {
        start = start >= 0 ? start : dataLabels.Length;
        var (w, h) = LabelBox(spec, label);
        var (from, whole) = (dataLabels.Length, new Box(x, y, w + LabelKeyRoom(spec), h));
        var own = Body(new Box(x + LabelKeyRoom(spec), y, w, h));
        if (spec.Key is { } entry)
        {
            var (wide, middle) = (LabelKey(entry, spec.Style), x + LabelKeyRoom(spec) - LabelKey(entry, spec.Style) + LabelKeyShift);
            dataLabels.Append(Key(entry, spec.Style, y + spec.Insets.T + BoxedLine(spec.Style) / 2,
                (middle - LegendLineHalf, middle + LegendLineHalf), middle, (middle - wide / 2, wide)));
            x += LabelKeyRoom(spec);
        }
        if (spec.Turn != 0)
        {
            var (wide, high) = Around((w, h), spec.Turn);
            dataLabels.Append(Turned(x + wide / 2, y + high / 2, spec.Turn));
            if (tip is { } at)
            {
                var (dx, dy, turned) = (at.X - x - wide / 2, at.Y - y - high / 2, -spec.Turn * Math.PI / 180);
                tip = (dx * Math.Cos(turned) - dy * Math.Sin(turned), dx * Math.Sin(turned) + dy * Math.Cos(turned));
            }
            (x, y) = (-w / 2, -h / 2);
        }
        var lineHeight = BoxedLine(spec.Style);
        if (spec.Form is { } form)
        {
            dataLabels.Append(FormedArea(spec, form, new Box(x, y, w, h), tip));
            (x, y, w, h) = TextRoom(spec, label, new Box(x, y, w, h));
        }
        if (label.Block is { } block)
            dataLabels.Append(Draw(block, new Box(x, y, w, h), spec.Form == null ? spec.SpPr : null));
        else
        {
            if (spec.Form == null)
                dataLabels.Append(Area(spec.SpPr, new Box(x, y, w, h), snap: false));
            var left = x + spec.Insets.L;
            var room = Math.Max(w - spec.Insets.L - spec.Insets.R, label.Lines.Max(line => Width(line, spec.Style)));
            var baseline = y + spec.Insets.T + BoxedAscent(spec.Style) + (h - spec.Insets.T - spec.Insets.B - label.Lines.Count * lineHeight) / 2;
            foreach (var line in label.Lines)
            {
                dataLabels.Append(Written(line, spec.Style, left + From(room, Width(line, spec.Style), spec.Side), baseline));
                baseline += lineHeight;
            }
        }
        if (spec.Turn != 0)
            dataLabels.Append(Upright());
        if (Marked)
        {
            var drawn = dataLabels.ToString(from, dataLabels.Length - from);
            dataLabels.Length = from;
            dataLabels.Append(Mark(ChartPartKind.DataLabel, drawn + own, whole, spec.Ser, spec.Pt));
        }
        // The label (and a pie label's leader line) builds with its point.
        if (spec.Ser >= 0 && dataLabels.Length > start)
        {
            dataLabels.Insert(start, PartStart(spec.Ser, spec.Pt));
            dataLabels.Append("</g>");
        }
    }

    /// <summary>
    /// Places a label at a point: centered, or <paramref name="offset"/> (3 pt) off it to one side (r, l, t, b); a moved
    /// label (c:manualLayout) is offset from there by fractions of the chart, or placed at its edge position.
    /// </summary>
    /// <param name="shape">The outline of what stands at the point, null for nothing.</param>
    /// <param name="point">The point the line to a moved label begins at, where that is another one.</param>
    void LabelAtPoint(LabelSpec spec, LabelLines label, double x, double y, string position, double offset = LabelOffset,
        IReadOnlyList<(double X, double Y)>? shape = null, (double X, double Y)? point = null)
    {
        var (w, h) = LabelSize(spec, label);
        var (lx, ly) = position switch
        {
            "l" => (x - offset - w, y - h / 2),
            "t" => (x - w / 2, y - offset - h),
            "b" => (x - w / 2, y + offset),
            "ctr" => (x - w / 2, y - h / 2),
            _ => (x + offset, y - h / 2),
        };
        var box = Moved(spec, new Box(lx, ly, w, h));
        var start = dataLabels.Length;
        LeaderTo(spec, box, [point ?? (x, y)], shape);
        DrawLabel(spec, label, box.X, box.Y, start, point ?? (x, y));
    }

    /// <summary>
    /// Whether a value lies beyond its axis and so shows no data label (c:showDLblsOverMax 0, as PowerPoint writes it;
    /// measured: 8 and 11 on an axis up to 6 go without labels).
    /// </summary>
    bool Beyond(AxisLayout axis, double value) =>
        !model.Says(model.Chart, "showDLblsOverMax", missing: true)
        && (value > axis.Scale.Max + 1e-9 * Math.Abs(axis.Scale.Max) || value < axis.Scale.Min - 1e-9 * Math.Abs(axis.Scale.Min));

    /// <summary>
    /// A label box moved by its manual position (c:manualLayout: offsets in fractions of the chart, or edges). One at
    /// the edge moves back into the chart, but not one that is wider than that (measured: xlsx/print/k-dates and c-longtexts).
    /// </summary>
    Box Moved(LabelSpec spec, Box box)
    {
        if (Classic && box.W <= width)
            box = InChart(box);
        if (spec.Manual is not { } manual)
            return box;
        var x = manual.X is { } mx ? manual.EdgeX ? mx * width : box.X + mx * width : box.X;
        var y = manual.Y is { } my ? manual.EdgeY ? my * height : box.Y + my * height : box.Y;
        box = box with { X = x, Y = y };
        return Classic ? InChart(box) : box;
    }

    // ---------------------------------------------------------------- axis titles

    sealed class AxisTitle
    {
        public required TextBlock Text { get; init; }
        public required Box Box { get; set; }
        public XElement? SpPr { get; init; }

        /// <summary>The room it takes. One that is larger than it may be begins there and runs over it.</summary>
        public required (double W, double H) Room { get; init; }
    }

    /// <summary>The layers of the letters of an axis's title: bold 10 pt, white in the black chart area of a legacy style's level 5 (powertools/CU001: "Vehicles").</summary>
    List<XElement?> AxisTitleLayers(XElement? own)
    {
        var fallback = new XElement(Ns.A + "defRPr", new XAttribute("sz", "1000"), new XAttribute("b", "1"));
        if (legacy is { Level: 5 })
            fallback.Add(new XElement(Ns.A + "solidFill", Scheme("bg1")));
        return Layers(own, "axisTitle", fallback);
    }

    /// <summary>What the title of an axis says without a text of its own: that of a cell, else Office's words for it.</summary>
    string AxisTitleWords(XElement element) => element.Element(Ns.C + "tx")?.Element(Ns.C + "strRef")?.Descendants(Ns.C + "v").FirstOrDefault()?.Value
        ?? (culture.TwoLetterISOLanguageName == "de" ? "Achsentitel" : "Axis Title");

    AxisTitle? BuildAxisTitle(ChartAxis axis)
    {
        // A deleted axis keeps its title (powertools/CU008, CU013: "Achsentitel" beside a 3D bar chart whose value
        // axis is deleted).
        if (axis.Title is not { } element)
            return null;
        List<XElement?> Under(XElement? own) => AxisTitleLayers(own);
        var rich = element.Element(Ns.C + "tx")?.Element(Ns.C + "rich");
        var words = AxisTitleWords(element);
        var (wide, high) = axis.Horizontal ? (TitleWide * width, AxisTitleHigh * height) : (AxisTitleHigh * width, TitleWide * height);
        var block = OwnBlock(rich, words, element.Element(Ns.C + "txPr"), Under, axis.Horizontal ? 0 : -90, wide, high);
        var (w, h) = block.Bounds;
        return new AxisTitle { Text = block, Box = new Box(0, 0, w, h), Room = (Math.Min(w, wide), Math.Min(h, high)), SpPr = element.Element(Ns.C + "spPr") };
    }

    string DrawAxisTitle(AxisLayout layout, AxisTitle title) =>
        Mark(ChartPartKind.AxisTitle, Draw(title.Text, title.Box.X + title.Box.W / 2, title.Box.Y + title.Box.H / 2, title.SpPr), title.Box, layout.Axis.Id);

    /// <summary>A manually positioned element (c:layout/c:manualLayout with edge positions).</summary>
    Box? ManualPosition(XElement? element, double w, double h)
    {
        var manual = element?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout");
        if (manual == null || ChartModel.Number(manual, "x") is not { } x || ChartModel.Number(manual, "y") is not { } y)
            return null;
        var mw = ChartModel.Number(manual, "w") is { } fw ? fw * width : w;
        var mh = ChartModel.Number(manual, "h") is { } fh ? fh * height : h;
        return new Box(x * width, y * height, mw, mh);
    }

    // ---------------------------------------------------------------- legend

    LegendLayout? BuildLegend(TitleLayout? title)
    {
        var element = model.Legend;
        if (element == null)
            return null;
        var style = Style(element.Element(Ns.C + "txPr"), "legend");
        var deleted = element.Elements(Ns.C + "legendEntry")
            .Where(e => model.Says(e, "delete", missing: false))
            .Select(e => e.Element(Ns.C + "idx").Int("val") ?? -1).ToHashSet();

        var entries = new List<LegendEntry>();
        var index = 0;
        foreach (var group in model.Groups)
        {
            if (group.IsSurface)
            {
                // Surface charts list their value bands; a wireframe's keys are hollow squares in the bands' lines
                // (measured with generated/charts-3d).
                var scale = SurfaceScale(group);
                var bands = Bands(scale);
                var wireframe = Wired(group);
                for (var b = 0; b < bands.Count; b++, index++)
                {
                    if (!deleted.Contains(index))
                        entries.Add(new LegendEntry(BandName(group, bands[b]), wireframe ? Fill.None : BandFill(group, b, bands.Count), BandLine(group, b, bands.Count), false, null, 0));
                }
                continue;
            }
            // Pies list their first series' points whatever series follow it (docx/external/libreoffice/
            // writerfilter-dmapper/layout-in-cell-2: a 3D pie of two series, the second empty, lists its categories).
            if (Varied(group) && group.Series.Count > 0 && !Mixed)
            {
                var series = group.Series[0];
                for (var i = 0; i < series.Values.Count; i++, index++)
                {
                    if (!deleted.Contains(index))
                        entries.Add(Entry(group, series, i, CategoryName(series, i)) with { Of = (plotOrder.GetValueOrDefault(series), i) });
                }
                continue;
            }
            // Beside others a pie is listed by the name of the series it shows, and rings by those of all.
            var list = group.Series.Take(Mixed && group is { IsPie: true, Type: not "doughnutChart" } ? 1 : int.MaxValue).Select((s, k) => (s, k)).ToList();
            if (Upward(group))
                list.Reverse();
            foreach (var (series, k) in list)
            {
                if (!deleted.Contains(series.Index))
                    entries.Add(Entry(group, series, -1, series.Name) with { Of = (plotOrder.GetValueOrDefault(series), -1) });
            }
            index += group.Series.Count;
        }
        // Trendlines follow the series.
        var before = index;
        foreach (var group in model.Groups)
        {
            foreach (var series in group.Series)
            {
                if (MeanLine(series) is { } mean)
                    entries.Add(new LegendEntry(MeanName(series.Name, German), Fill.None, MeanOutline(mean, group, series), true, null, series.Index) { Of = (plotOrder.GetValueOrDefault(series), -1) });
                foreach (var trendline in series.Element.Elements(Ns.C + "trendline"))
                {
                    if (!deleted.Contains(index++))
                        entries.Add(new LegendEntry(TrendName(trendline, series), Fill.None, TrendOutline(trendline, group, series), true, null, series.Index) { Of = (plotOrder.GetValueOrDefault(series), -1), Trend = index - before - 1 });
                }
            }
        }
        if (entries.Count == 0)
            return null;
        // LibreOffice lists each kind of series as a whole, whatever axes they stand on, and each series with its lines behind it.
        if (ChartRemarks.Read(element, "order") == "kinds")
        {
            var listed = model.Groups.GroupBy(g => g.Type).SelectMany(kind => kind.SelectMany(g => g.Series).OrderBy(s => Upward(kind.First()) ? -s.Index : s.Index)).Select(s => plotOrder.GetValueOrDefault(s)).ToList();
            entries = [.. entries.OrderBy(e => listed.IndexOf(e.Of.Series))];
        }
        if (ex != null)
            return ExLegend(element, style, entries, title);

        // Bars side by side, and stacked columns, lines and areas in a legend at the side, list their series in their
        // visual order (measured in all three programs on 36 kinds, and with LibreOffice's stacked-non-stacked-mix-y-axis, Series 3, 2, 1 at the right).
        bool Upward(ChartGroup group) => SeenUpward(group) && (!group.Stacked || (ChartModel.Val(element, "legendPos") ?? "r") is "r" or "l");

        var position = ChartModel.Val(element, "legendPos") ?? "r";
        var lineHeight = LineHeight(style);
        var layout = new LegendLayout
        {
            Position = position,
            Style = style,
            Entries = entries,
            Box = new Box(0, 0, 0, 0),
            Overlay = model.Says(element, "overlay"),
            SpPr = element.Element(Ns.C + "spPr"),
            LongKeys = entries.Any(e => e.LineKey && e.Outline is { Visible: true, Dash: not "solid" }),
            WideKeys = KeysBesideLines(entries),
        };

        // An entry is [key/2][key][key/2][text]; square keys are 0.45 L wide, line keys 12 pt.
        double Key(LegendEntry e) => layout.LongKeys ? LongKeyText / 2 : e.LineKey || layout.WideKeys ? LegendLineKey : LegendKey * lineHeight;
        var top = title is { Overlay: false } ? title.Bottom : above;
        var box = position is "t" or "b" ? FlatLegend(layout, top, Key) : UprightLegend(layout, top, Key);
        var manual = ManualPosition(element, box.W, box.H);
        layout.Box = manual ?? box;
        // The plot is laid out beside the automatic legend, and the legend drawn where its layout says, as titles are
        // (Word: libreoffice/extras-layout/tdf132956, the plot 433.8 pt wide beside a legend placed across the chart;
        // legend-itemorder-min: below the plot an automatic row's height, the legend at the right; PowerPoint:
        // local/pielay-*, tdf122765's plot the same with its legend moved, also to the other side).
        layout.Room = WithButtons(layout, box) ?? (manual != null ? box : null);
        var word = manual != null && slide.Presentation.Word;
        var sized = element.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout") is { } sizedLayout
            && (ChartModel.Number(sizedLayout, "w") != null || ChartModel.Number(sizedLayout, "h") != null);
        var widths = entries.Select(e => 2 * Key(e) + Width(e.Text, style)).ToList();
        if (sized && word && widths.Sum() <= layout.Box.W - 4)
        {
            // In Word entries that fit side by side in a legend of its own size stand in a row, in equal gaps across
            // it and centered down it (tdf132956: three entries of 46 pt in 432 pt, their keys at 147.6, 267.1 and
            // 386.6 pt); others one below another (legend-itemorder-min, a legend 67.5 pt wide: FitLegend).
            var gap = (layout.Box.W - widths.Sum()) / (entries.Count + 1);
            layout.Placed.Clear();
            var x = gap;
            for (var i = 0; i < entries.Count; i++)
            {
                layout.Placed.Add((entries[i], x, layout.Box.H / 2));
                x += widths[i] + gap;
            }
        }
        else if (sized && (position is not ("t" or "b") || word))
            FitLegend(layout, lineHeight, Key);
        return layout;
    }

    /// <summary>What a legend shows for a series (point −1) or for one of its points, of which the labels show the key, too.</summary>
    LegendEntry Entry(ChartGroup group, ChartSeries series, int point, string text)
    {
        var (line, varied) = (LineKey(group, series), point >= 0 && Varied(group));
        var marker = !group.HasLines ? null : point < 0 ? Marker(group, series) : PointMarker(series, point, Marker(group, series));
        return new LegendEntry(text, PointFill(group, series, point), group.HasLines ? SeriesOutline(group, series, varied ? point : -1) : PointOutline(series, point),
            line, marker, varied ? point : series.Index, MarkerOnly: group.HasLines && !line, Circle: group.IsBubble) { Place = AutoPointColor(group, series, point), Varied = varied };
    }

    /// <summary>
    /// The lines of the entries of a legend by itself, which are narrower than <paramref name="most"/> with their keys: they
    /// break between words, after hyphens, and within a word that is wider than a line, which begins one of its own. Where
    /// there are more than <paramref name="lines"/>, the last ends in an ellipsis. Of a name 511 letters count (measured in
    /// Excel, PowerPoint and Word with 108 legends at each side of a chart, letters of 8 to 24 pt: xlsx/print/c-longlegends).
    /// </summary>
    List<LegendEntry> LegendTexts(LegendLayout layout, Func<LegendEntry, double> key, double most, int lines) => [.. layout.Entries.Select(entry =>
    {
        var room = Math.Max(1, most - 2 * key(entry) - LegendTextRest);
        var broken = WrapLabel(Pieces(entry.Text.Length > LegendLetters ? entry.Text[..LegendLetters] : entry.Text), layout.Style, room);
        return entry with { Lines = broken.Count <= lines ? broken : [.. broken.Take(lines - 1), CutShort(broken[lines - 1], layout.Style, room)] };
    })];

    /// <summary>How high the place of an entry of so many lines is, to which the gap between them does not count (measured in 19 fonts: xlsx/print/c-chartfonts).</summary>
    static double LegendRow(TextStyle style, int lines) => 0.99 * lines * LineHeight(style) + LegendRowPadding;

    static double LegendWidth(LegendEntry entry, TextStyle style, Func<LegendEntry, double> key) => 2 * key(entry) + entry.Lines!.Max(line => Width(line, style));

    /// <summary>
    /// A legend above or below the plot, at most nine tenths as wide as the chart: one row 1.2 times as wide as the entries,
    /// which share the extra space in equal gaps, a row that does not fit is squeezed to the maximum width, and wraps into balanced
    /// rows when even that fails. Every row is as high as the entry with the most lines needs, which go up to half of the chart below
    /// the title; the frame ends below the first line of the last row, 1.5 pt higher than a single one. The rows shown begin, with a
    /// fifth of a row, in half of that height, counted in whole pixels; there is room for one more where there are others, if need
    /// be up to the edge of the chart. Only the first entry is shown if its lines take more than two sevenths (measured as in
    /// <see cref="LegendTexts"/>, and on 260 charts 35 to 160 pt high).
    /// </summary>
    Box FlatLegend(LegendLayout layout, double top, Func<LegendEntry, double> key)
    {
        var row1 = InLegend.Count > 0 ? ButtonHigh : 0;
        var (style, most, room) = (layout.Style, 0.9 * (width - beside) - (row1 > 0 ? 1.5 : 0), Floor - top);
        var line = LineHeight(style);
        var entries = LegendTexts(layout, key, most, (int)Math.Max(1, Math.Floor(room / 2 / line + 1e-6)));
        var widths = entries.Select(e => LegendWidth(e, style, key)).ToList();
        var lines = entries.Max(e => e.Lines!.Count);
        var row = LegendRow(style, lines);
        var (columns, rows) = (entries.Count, 1);
        if (widths.Sum() > most)
        {
            var fitting = Math.Max(1, (int)Math.Floor(most / widths.Max() + 1e-9));
            rows = (entries.Count + fitting - 1) / fitting;
            columns = (entries.Count + rows - 1) / rows;
            rows = (entries.Count + columns - 1) / columns;
        }
        double Frame(int count) => count == 1 ? row : (count - 1) * row + LegendRow(style, 1) - 1.5;
        var high = Frame(rows);
        if (rows > 1 && lines * line > room / 3.5)
            (columns, rows, high) = (1, 1, row);
        else if (rows > 1 && Math.Max(1, (int)Math.Floor((room / 2 - (row1 > 0 ? row1 + 2 : 0)) / (Math.Floor(lines * line / 0.75) * 0.75 + LegendRowPadding) + 0.8175)) is var shown && shown < rows)
            (rows, high) = (shown, Frame(shown + 1));
        double wide, gap = 0;
        if (rows == 1)
        {
            var sum = widths.Take(columns).Sum();
            wide = Math.Min(sum * 1.2, most);
            gap = (wide - sum) / (columns + 1);
        }
        else
        {
            var column = widths.Max();
            wide = columns * column;
            widths = [.. widths.Select(_ => column)];
        }
        for (var i = 0; i < Math.Min(entries.Count, rows * columns); i++)
        {
            var (down, along) = Math.DivRem(i, columns);
            layout.Placed.Add((entries[i], gap + Enumerable.Range(down * columns, along).Sum(j => widths[j] + gap), row * down + LegendRow(style, 1) / 2));
        }
        return new Box((beside + width - wide) / 2, layout.Position == "b" ? Math.Max(0, Floor - EdgeGap - high) : top + EdgeGap + (row1 > 0 ? row1 + 0.75 : 0), wide, high);
    }

    /// <summary>
    /// A legend beside the plot, at most a third as wide as the chart and 3 pt, and nine tenths as high as the chart below its title. Every
    /// entry is as high as the one with the most lines needs. Where not all fit, those are shown that do, and then, if the last entry has a
    /// single line, as many more as fit in rows of one line, whatever they have themselves (measured as in <see cref="LegendTexts"/>, and
    /// on 260 charts 35 to 160 pt high: the heights that show one more entry within 0.3 pt).
    /// </summary>
    Box UprightLegend(LegendLayout layout, double top, Func<LegendEntry, double> key)
    {
        var (style, most, room) = (layout.Style, (width - beside) / 3, 0.9 * (Floor - top) + 3.42 - 2 * Stack);
        // What an entry of so many lines takes of the room, a little more than it is high when drawn.
        double Taken(int lines) => lines * LineHeight(style) + LegendRowPadding;
        var entries = LegendTexts(layout, key, most, (int)Math.Max(1, Math.Floor((room - LegendRowPadding) / LineHeight(style) + 1e-6)));
        var lines = entries.Max(e => e.Lines!.Count);
        var (row, single) = (LegendRow(style, lines), LegendRow(style, 1));
        var whole = Math.Clamp((int)Math.Floor(room / Taken(lines) + 1e-6), InLegend.Count > 0 ? 0 : 1, entries.Count);
        var (high, taken) = (0.0, 0.0);
        for (var i = 0; i < entries.Count; i++)
        {
            taken += i < whole ? Taken(lines) : Taken(1);
            if (i >= whole && (entries[^1].Lines!.Count > 1 || taken > room + 1e-6))
                break;
            layout.Placed.Add((entries[i], VerticalLegendPadding, high + single / 2));
            high += i < whole ? row : single;
        }
        // As wide as the widest entry, shown or not (measured: xlsx/print/k-dates), but under buttons as the widest that is shown (k-pivots2) and at least as these, which are no
        // wider than its entries may be.
        var shown = InLegend.Count > 0 && layout.Placed.Count > 0 ? layout.Placed.Select(p => p.Entry) : entries;
        var wide = Math.Min(shown.Max(e => LegendWidth(e, style, key)) + 2 * VerticalLegendPadding, most) + VerticalLegendExtra;
        wide = Math.Max(wide, Math.Min(InLegend.Select(ButtonWide).DefaultIfEmpty(0).Max(), most));
        // One in the corner that takes more than a third of the height has the plot beside it, and both stand 6 pt lower (measured in Excel on the heights of 64 charts that change it).
        layout.Beside = layout.Position == "tr" && Classic && high > (Floor - top - EdgeGap) / 3;
        // Buttons without an entry beneath stand as if there were a little of one.
        if (layout.Placed.Count == 0)
            high = 3.42;
        var (left, down) = BesideButtons(layout, top, wide, high);
        return new Box(left, down, wide, high);
    }

    /// <summary>
    /// The entries of a legend at the side given a size of its own (c:manualLayout w, h): the text wraps at the legend's
    /// width less 4 pt and the key's room; as many entries show as slots of the tallest entry's height the legend's
    /// height begins, k = min(n, ceil(height / tallest)), each in an equal slot of height / k, the tallest centered in
    /// it and the others at the same top; entries are centered across (measured through COM with legends 90 to 280 pt
    /// tall and 90 to 170 pt wide; LibreOffice's tdf122765 shows 7 of 9 entries).
    /// </summary>
    void FitLegend(LegendLayout layout, double lineHeight, Func<LegendEntry, double> key)
    {
        var entries = layout.Entries;
        if (entries.Count == 0)
            return;
        var (w, h) = (layout.Box.W, layout.Box.H);
        var wrapped = entries.Select(e => WrapWords(e.Text, layout.Style, Math.Max(1, w - 4 - 2 * key(e)))).ToList();
        var tallest = wrapped.Max(lines => Math.Max(1, lines.Count)) * lineHeight;
        var shown = Math.Clamp((int)Math.Ceiling(h / tallest - 1e-9), 1, entries.Count);
        var slot = h / shown;
        var entryWidth = Math.Min(w - 4, Enumerable.Range(0, shown).Max(i => 2 * key(entries[i]) + wrapped[i].DefaultIfEmpty("").Max(line => Width(line, layout.Style))));
        layout.Placed.Clear();
        for (var i = 0; i < shown; i++)
            layout.Placed.Add((entries[i] with { Lines = wrapped[i] }, (w - entryWidth) / 2, i * slot + (slot - tallest) / 2 + lineHeight / 2));
    }

    string DrawLegend(LegendLayout legend)
    {
        var svg = new StringBuilder(Area(legend.SpPr, legend.Ex && Excel ? ExcelLegendGround(legend.Box) : legend.Box, snap: false));
        var style = legend.Style;
        var (lineHeight, step) = (LineHeight(style), LineStep(style));
        // The last lines of an entry may run out of the legend, but not out of the chart.
        var beyond = !legend.Ex && legend.Placed.Exists(p => legend.Box.Y + p.RowCenter + ((p.Entry.Lines?.Count ?? 1) - 0.5) * step > height);
        if (beyond)
            svg.Append(Cut(new Box(0, 0, width, height)));
        var place = -1;
        foreach (var (entry, x, rowCenter) in legend.Placed)
        {
            place++;
            var left = legend.Box.X + x;
            var center = legend.Box.Y + rowCenter;
            if (legend.Ex)
            {
                svg.Append(Mark(ChartPartKind.LegendEntry, entry, place, ExLegendEntry(entry, style, left, center)));
                continue;
            }
            var baseline = CenteredBaseline(style, center);
            // Key geometry in points from the entry's left edge: line keys, square keys (in line heights), or the
            // longer keys of legends with a dashed line.
            double lineFrom = LegendLineCenter - LegendLineHalf, lineTo = LegendLineCenter + LegendLineHalf, markerAt, squareAt, textAt;
            if (legend.LongKeys)
                (lineFrom, lineTo, markerAt, squareAt, textAt) = (LongKeyLineFrom, LongKeyLineTo,
                    entry.LineKey ? (LongKeyLineFrom + LongKeyLineTo) / 2 : LongKeyMarker, LongKeyText / 2 - LegendKey / 2 * lineHeight, LongKeyText);
            else if (entry.LineKey || legend.WideKeys)
                (markerAt, squareAt, textAt) = (LegendLineCenter, LegendKeyLeft * lineHeight, LegendLineText);
            else
                (markerAt, squareAt, textAt) = ((LegendKeyLeft + LegendKey / 2) * lineHeight, LegendKeyLeft * lineHeight, LegendText * lineHeight);
            var square = legend.WideKeys && !entry.Circle ? (left + lineFrom, lineTo - lineFrom) : (left + squareAt, LegendKey * lineHeight);
            var key = Key(entry, style, center, (left + lineFrom, left + lineTo), left + markerAt, square);
            var (keyFrom, keyWide) = entry.LineKey ? (left + lineFrom, lineTo - lineFrom) : square;
            var drawn = new StringBuilder(Mark(ChartPartKind.LegendKey, entry, place, key, new Box(keyFrom, center - LegendKey * lineHeight / 2, keyWide, LegendKey * lineHeight)));
            var lines = entry.Lines ?? [entry.Text];
            for (var k = 0; k < lines.Count; k++)
                drawn.Append(Written(lines[k], style, left + textAt, baseline + k * step));
            var letters = new Box(left + textAt, center - lineHeight / 2, lines.Max(line => Width(line, style)), lineHeight);
            drawn.Append(Body(letters));
            svg.Append(Mark(ChartPartKind.LegendEntry, entry, place, drawn.ToString()));
            // Entries there is no room for count all the same, and the next one is told to stand below the last (measured in Excel).
            for (var i = place + 1; Marked && place == legend.Placed.Count - 1 && i < legend.Entries.Count; i++)
                svg.Append(Mark(ChartPartKind.LegendEntry, legend.Entries[i], i, Body(letters with { Y = letters.Y + (place > 0 ? rowCenter - legend.Placed[place - 1].RowCenter : lineHeight) })));
        }
        return Mark(ChartPartKind.Legend, svg.Append(beyond ? "</g>" : "").ToString(), legend.Box);
    }

    /// <summary>
    /// The key of a legend's entry at the height <paramref name="center"/>: a line and its marker, both no larger than its
    /// letters allow, else a square, which is a circle for bubbles.
    /// </summary>
    string Key(LegendEntry entry, TextStyle style, double center, (double From, double To) line, double marker, (double At, double Wide) square)
    {
        if (entry.LineKey || entry.MarkerOnly)
        {
            var svg = "";
            if (entry.LineKey && entry.Outline is { Visible: true } drawn)
            {
                drawn = drawn with { WidthEmu = Math.Min(drawn.WidthEmu, KeyLine(style.Size) * 12700) };
                var (a, b) = (SnapPoint((line.From, center), drawn), SnapPoint((line.To, center), drawn));
                svg = $"<path d=\"M{Px(a.X)} {Px(a.Y)}L{Px(b.X)} {Px(b.Y)}\" fill=\"none\"{paint.Stroke(drawn, 0, 0, defs)}/>";
            }
            return entry.Marker == null ? svg
                : svg + DrawMarker(entry.Marker, entry.MarkerIndex, marker, center, entry.Fill, entry.Outline, style.Size, entry.Varied ? entry.Place : null);
        }
        var key = LegendKey * LineHeight(style);
        // Excel draws their outlines as wide as those of the shapes, around them.
        var outline = entry.Outline is { Visible: true } o ? o with { WidthEmu = Classic ? o.WidthEmu : Math.Min(o.WidthEmu, 19050) } : null;
        if (entry.Circle)
        {
            var (x, r) = (square.At + key / 2, key / 2);
            return $"<circle cx=\"{Px(x)}\" cy=\"{Px(center)}\" r=\"{Px(r)}\"{FillOver(entry.Fill, (x - r, center - r, key, key))}{paint.Stroke(outline, key, key, defs)}/>";
        }
        // Hollow keys (wireframe surfaces) draw their outline on whole pixels like PowerPoint's.
        var hollow = entry.Fill is NoFill;
        return Rect(new Box(square.At, center - key / 2, square.Wide, key), entry.Fill, outline, snap: hollow, nudge: hollow ? 0.5 : 0);
    }

    // ---------------------------------------------------------------- series colors

    /// <summary>
    /// The automatic color of series or point <paramref name="index"/> of <paramref name="count"/> (default: the chart's
    /// series): the colors of the chart's Office 2007 style; in Office 2016 charts their color style part's, else the
    /// accents.
    /// </summary>
    RgbColor AutoColor(int index, int? count = null)
    {
        if (legacy != null)
            return LegacyColor(index, count ?? AllSeriesCount);
        var palette = colorStyle?.Elements().Where(e => e.Name.Namespace == Ns.A).ToList() ?? [];
        var variations = colorStyle?.Elements(Ns.Cs + "variation").ToList() ?? [];
        if (palette.Count == 0)
            palette = Enumerable.Range(1, 6).Select(i => new XElement(Ns.A + "schemeClr", new XAttribute("val", $"accent{i}"))).ToList();
        // A color style varying one color (meth withinLinear, Office's monochromatic palettes) spreads its n colors
        // evenly about it from a shade to a tint: the i-th v = 0.7 (2i + 1 − n) / (n + 1) of the way, darker by −v
        // below, lighter by v above, in linear light (measured with docx/local/bxl-*: Word's box plots of one to six
        // series on accent1 and accent2, all 29 colors within one level; openxml-sdk's Of16-07 waterfall takes the
        // first three of four).
        // withinLinearReversed goes from the tint to the shade (measured in Excel, colors 21 to 26).
        if ((string?)colorStyle?.Attribute("meth") is ("withinLinear" or "withinLinearReversed") and var method)
        {
            var n = Math.Max(1, count ?? paletteSize ?? AllSeriesCount);
            var v = 0.7 * (2 * (index % n) + 1 - n) / (n + 1) * (method == "withinLinear" ? 1 : -1);
            var varied = new XElement(palette[0]);
            if (Math.Abs(v) > 1e-9)
                varied.Add(new XElement(Ns.A + (v < 0 ? "shade" : "tint"), new XAttribute("val", (long)Math.Round((1 - Math.Abs(v)) * 100000))));
            return colors.Resolve(varied);
        }
        var color = new XElement(palette[index % palette.Count]);
        var cycle = index / palette.Count;
        if (variations.Count > 0)
            color.Add(variations[cycle % variations.Count].Elements());
        return colors.Resolve(color);
    }

    Fill PointFill(ChartGroup group, ChartSeries series, int point)
    {
        if (point >= 0 && series.Points.TryGetValue(point, out var dPt) && FillReader.FindFill(dPt.Element(Ns.C + "spPr")) is { } own)
            return ReadFill(own);
        // A fill of the series' own colors its points without one, even where the colors vary by point (measured:
        // LibreOffice's tdf150176 and tdf146756, the first slice in the series' bg2).
        if (FillReader.FindFill(series.SpPr) is { } fill)
            return ReadFill(fill);
        var color = AutoPointColor(group, series, point);
        // Excel shades bodies only in the styles whose series take the accents in turn (xlsx/print/c-solidstyles: columns, pies, areas and lines in seven styles).
        if (slide.Presentation.Excel && legacy is { FillStyle: 3, Variant: not 1 } && group.Type.EndsWith("3DChart", StringComparison.Ordinal))
            return new SolidFill(color);
        return legacy != null ? LegacyFill(color) : (ex != null ? StyledFill("dataPoint", color) : null) ?? new SolidFill(color);
    }

    /// <summary>Whether a surface is a net of lines, which has to be said: neither a missing c:wireframe nor one without its val means it (measured in Excel).</summary>
    static bool Wired(ChartGroup group) => ChartModel.Val(group.Element, "wireframe") is "1" or "true";

    /// <summary>The automatic color of a data point (−1: of the series): by point where the group varies colors, else the series'.</summary>
    RgbColor AutoPointColor(ChartGroup group, ChartSeries series, int point) =>
        point >= 0 && Varied(group) ? AutoColor(point, series.Values.Count) : AutoColor(series.Index);

    /// <summary>
    /// Whether every point has a color of its own (c:varyColors): those of the rings of a pie, and those of a series that is alone in
    /// its group. Of a line it is that of the marker, which has another sign, too, and of the piece that leads to it, and the
    /// legend lists the points instead of the series (measured in Excel: xlsx/print/c-leftout).
    /// </summary>
    static bool Varied(ChartGroup group) => group.VaryColors && (group.Series.Count == 1 || group.IsPie);

    /// <summary>
    /// How a picture fills a point (c:pictureOptions of the point, else of the series): stretched (the default),
    /// stacked at its proportions, or stacked one per c:pictureStackUnit.
    /// </summary>
    static (string Format, double Unit) PictureOptions(ChartSeries series, int point)
    {
        var options = (series.Points.TryGetValue(point, out var dPt) ? dPt.Element(Ns.C + "pictureOptions") : null)
                      ?? series.Element.Element(Ns.C + "pictureOptions");
        return (ChartModel.Val(options, "pictureFormat") ?? "stretch", Math.Max(1e-9, ChartModel.Number(options, "pictureStackUnit") ?? 1));
    }

    /// <summary>A bar filled with copies of its picture, a tile long each along the value direction from the base.</summary>
    string StackedPicture(Box box, PictureFill picture, Outline? outline, bool horizontal, double basePosition, double tile)
    {
        var id = paint.NewId("stack");
        var (x0, y0, w, h) = (box.X * PxPerPt, box.Y * PxPerPt, box.W * PxPerPt, box.H * PxPerPt);
        var t = tile * PxPerPt;
        var origin = basePosition * PxPerPt;
        var (px, py, pw, ph) = horizontal ? (origin, y0, t, h) : (x0, origin, w, t);
        defs.Append($"<pattern id=\"{id}\" patternUnits=\"userSpaceOnUse\" x=\"{Units.Css(px)}\" y=\"{Units.Css(py)}\" width=\"{Units.Css(pw)}\" height=\"{Units.Css(ph)}\">" +
                    $"<image href=\"{picture.Image}\" width=\"{Units.Css(pw)}\" height=\"{Units.Css(ph)}\" preserveAspectRatio=\"none\"/></pattern>");
        return $"<rect x=\"{Units.Css(x0)}\" y=\"{Units.Css(y0)}\" width=\"{Units.Css(w)}\" height=\"{Units.Css(h)}\" fill=\"url(#{id})\"{paint.Stroke(outline, w, h, defs)}/>";
    }

    /// <summary>
    /// The fill and line of a negative bar of a series that inverts them (c:invertIfNegative, catalog: chart.barColumn):
    /// the fill of c14:invertSolidFillFmt, else white, and a black hairline where the series draws no line (measured:
    /// white bars with black outlines); null where the point has a fill of its own or the series does not invert.
    /// </summary>
    (Fill Fill, Outline? Line)? Inverted(ChartSeries series, int point)
    {
        if (!model.Says(series.Element, "invertIfNegative"))
            return null;
        if (series.Points.TryGetValue(point, out var dPt) && FillReader.FindFill(dPt.Element(Ns.C + "spPr")) != null)
            return null;
        return BelowZero(series, point);
    }

    (Fill Fill, Outline? Line) BelowZero(ChartSeries series, int point)
    {
        var format = series.Element.Descendants().FirstOrDefault(e => e.Name.LocalName == "invertSolidFillFmt")?.Elements().FirstOrDefault();
        var fill = FillReader.FindFill(format) is { } own ? ReadFill(own) : new SolidFill(RgbColor.White);
        var line = PointOutline(series, point) is { Visible: true } visible
            ? visible
            : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "miter", 8, "sng");
        return (fill, line);
    }

    /// <summary>
    /// The edge of a bar, area, slice or bubble: the point's own a:ln, else the series', over the automatic edge of the
    /// Office 2007 style of a chart without style part.
    /// </summary>
    Outline? PointOutline(ChartSeries series, int point)
    {
        var layers = !groupOf.TryGetValue(series, out var group) ? [] : legacy != null ? LegacyEdge(AutoPointColor(group, series, point))
            : ex != null && !(Excel && ex.Layout == "boxWhisker") && StyledLine("dataPoint", AutoPointColor(group, series, point)) is { } styled ? [styled] : [];
        if (point >= 0 && series.Points.TryGetValue(point, out var dPt) && dPt.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } own)
            layers.Add((own, colors));
        else if (series.SpPr?.Element(Ns.A + "ln") is { } ln)
            layers.Add((ln, colors));
        return layers.Count > 0 ? OutlineReader.Merge(layers) : null;
    }

    /// <summary>
    /// The line of a line or scatter series: its own a:ln over an automatic line (2.25 pt; in charts without style
    /// part the Office 2007 style's); the edge of other series.
    /// </summary>
    /// <param name="point">The point whose own line comes over the series': of the segment that ends at it; −1 for none.</param>
    Outline? SeriesOutline(ChartGroup group, ChartSeries series, int point = -1)
    {
        var own = series.SpPr?.Element(Ns.A + "ln");
        if (!group.HasLines)
            return PointOutline(series, -1);
        var color = AutoPointColor(group, series, point);
        var automatic = legacy != null
            ? LegacySeriesLine(color)
            : new XElement(Ns.A + "ln", new XAttribute("w", "28575"), new XAttribute("cap", "rnd"),
                new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')))),
                new XElement(Ns.A + "round"));
        var layers = new List<(XElement, ColorContext)> { (automatic, colors) };
        if (own != null) layers.Add((own, colors));
        if (SegmentLine(series, point) is { } segment) layers.Add((segment, colors));
        return OutlineReader.Merge(layers);
    }

    // ---------------------------------------------------------------- axis charts

    Box PlotBox(Box outer, bool square)
    {
        if (PlotLayout() is { } manual)
            return manual.Box;
        if (!square)
            return outer;
        var size = Math.Min(outer.W, outer.H);
        return new Box(outer.X + (outer.W - size) / 2, outer.Y + (outer.H - size) / 2, size, size);
    }

    /// <summary>A manual plot area layout targeting the inner plot area.</summary>
    Box? ManualPlot() => PlotLayout() is { Inner: true } layout ? layout.Box : null;

    /// <summary>A manual layout of the plot area with its axis labels (layoutTarget outer, the default).</summary>
    Box? ManualOuterPlot() => PlotLayout() is { Inner: false } layout ? layout.Box : null;

    /// <summary>
    /// The plot area's manual layout (c:manualLayout, catalog: chart.titleLegend) in points, and whether it places the
    /// inner plot area (layoutTarget inner) or the plot area with its axis labels (outer, the default): x and y are edge
    /// positions, w and h sizes (wMode, hMode factor) or the far edges (edge), all in fractions of the chart.
    /// </summary>
    (Box Box, bool Inner)? PlotLayout()
    {
        var manual = model.PlotArea?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout");
        if (manual == null || ChartModel.Number(manual, "x") is not { } x || ChartModel.Number(manual, "y") is not { } y
            || ChartModel.Number(manual, "w") is not { } w || ChartModel.Number(manual, "h") is not { } h)
            return null;
        if (ChartModel.Val(manual, "wMode") == "edge") w -= x;
        if (ChartModel.Val(manual, "hMode") == "edge") h -= y;
        return (new Box(x * width, y * height, Math.Max(0, w) * width, Math.Max(0, h) * height), ChartModel.Val(manual, "layoutTarget") == "inner");
    }

    /// <summary>
    /// The names at an axis of categories, of which there may be more than the chart has. Those that are numbers, days as a rule, take the
    /// number format of the axis, if it has one of its own, else those of their cells (catalog: chart.axes; measured: serial dates with mmm yy read "Jan 23").
    /// Where the file tells fewer names than there are values the others have none; only where it tells none at all they are counted
    /// (measured with names for three of five values: xlsx/print/c-leftout).
    /// </summary>
    /// <param name="axis">The axis.</param>
    /// <param name="named">The series the categories are told of.</param>
    /// <param name="count">How many categories the chart has.</param>
    /// <param name="ahead">How many places without a point follow them, which have no names but on an axis of dates (see <see cref="EmptyPeriods"/>).</param>
    List<string> CategoryNames(ChartAxis? axis, ChartSeries? named, int count, int ahead = 0)
    {
        string Number(double number, int i) => Told(number, axis?.OwnFormat ?? named!.CategoryFormats.GetValueOrDefault(i) ?? named.CategoryFormatCode);
        var numbers = named?.CategoryNumbers ?? [];
        return [.. Enumerable.Range(0, count).Select(i => numbers.ElementAtOrDefault(i) is { } number ? Number(number, i) : OwnName(named, i)),
            .. Enumerable.Range(count, ahead).Select(i => Following(named, count, i - count + 1) is { } day ? Number(day, i) : "")];
    }

    /// <summary>The name the file gives a point's category: empty where it only names others, the point's number where it names none.</summary>
    string CategoryName(ChartSeries? series, int point) => FullName(series, point) ?? OwnName(series, point);

    /// <summary>The same without the groups the point stands in, which an axis shows by themselves.</summary>
    string OwnName(ChartSeries? series, int point) =>
        series?.Categories.ElementAtOrDefault(point) ?? (series?.Categories.Count > 0 ? "" : (point + 1).ToString(culture));

    /// <summary>
    /// A point's name with those of the groups it stands in before it where the names have several levels, "North Aix", as legends, labels and
    /// nets tell it (measured in Excel: xlsx/print/k-pivots2); null for a point without any.
    /// </summary>
    static string? FullName(ChartSeries? series, int point)
    {
        var own = series?.Categories.ElementAtOrDefault(point);
        if (series is not { OuterCategories.Count: > 0 } || point >= Math.Max(series.Categories.Count, series.OuterCategories[0].Count))
            return own;
        var (names, from) = (new List<string>(), 0);
        foreach (var level in series.OuterCategories.AsEnumerable().Reverse())
        {
            // A group begins at its name and ends where the next one of its level or of one farther out does.
            for (var i = Math.Min(point, level.Count - 1); i >= from; i--)
            {
                if (level[i] is not { Length: > 0 } name)
                    continue;
                from = i;
                names.Add(name);
                break;
            }
        }
        if (own is { Length: > 0 })
            names.Add(own);
        return names.Count > 0 ? string.Join(' ', names) : own;
    }

    /// <summary>The names around a net.</summary>
    List<string> NamesAround(ChartAxis? axis, ChartSeries? series, int count) =>
        series is { OuterCategories.Count: > 0 } ? [.. Enumerable.Range(0, count).Select(i => CategoryName(series, i))] : CategoryNames(axis, series, count);

    /// <summary>The number of the day, month or year that comes so many of them after the last category of an axis of dates; null on others.</summary>
    double? Following(ChartSeries? named, int count, int places)
    {
        if (named?.CategoryNumbers.ElementAtOrDefault(count - 1) is not { } last || groupOf.GetValueOrDefault(named)?.TimeUnit is not { } unit)
            return null;
        var shift = model.Date1904 ? ChartModel.From1904 : 0;
        if (unit == "days")
            return last + places;
        var day = DateTime.FromOADate(Math.Min(last + shift, DateAxis.Last - 366 * places));
        return (unit == "months" ? day.AddMonths(places) : day.AddYears(places)).ToOADate() - shift;
    }

    string AxisChart(List<ChartGroup> groups, Box outer, LegendLayout? legend, TitleLayout? title)
    {
        // Axes used by the groups, with their labels and scales.
        var axes = new List<AxisLayout>();
        foreach (var axis in model.Axes)
        {
            var users = groups.Where(g => g.AxisIds.Contains(axis.Id)).ToList();
            if (users.Count == 0)
                continue;
            axes.Add(new AxisLayout
            {
                Axis = axis,
                Groups = users,
                Style = Style(axis.TxPr, axis.IsValue ? "valueAxis" : "categoryAxis"),
            });
        }
        foreach (var layout in axes)
            layout.Side = LabelSide(layout, axes);
        var onNames = PointsOnNames(groups, axes);
        foreach (var layout in axes.Where(a => !a.Axis.IsValue))
        {
            var crossing = axes.FirstOrDefault(a => a.Axis.Id == layout.Axis.CrossAxisId);
            var series = layout.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).ToList();
            // As many categories as the series have values, more category names unseen (measured with docx/local/csx-*:
            // a line of 13 values with 15 cached categories at the 13 places of the columns beside it, its category axis
            // shown or not; LibreOffice's extras-layout/tdf138773).
            layout.Categories = series.Count == 0 ? 0 : series.Max(s => s.Values.Count > 0 ? s.Values.Count : s.Categories.Count);
            var withNames = series.FirstOrDefault(s => s.Categories.Count > 0);
            // Names of several levels stand between lines, so that every category has room of its own, whatever the axis says (measured in Excel: xlsx/print/k-pivots2).
            var outerLevels = withNames?.OuterCategories ?? [];
            var leveled = outerLevels.Count > 0 && !model.Says(layout.Axis.Element, "noMultiLvlLbl");
            layout.Between = crossing?.Axis.CrossBetween != "midCat" || leveled;
            var (lead, ahead) = EmptyPeriods(layout);
            ahead = Math.Max(ahead, AheadOfPoints(layout, onNames.Where(p => p.Value == layout).Select(p => p.Key)));
            layout.Labels = CategoryNames(layout.Axis, withNames, layout.Categories, ahead);
            (layout.Lead, layout.Ahead, layout.Categories) = (lead, ahead, layout.Categories + ahead);
            // Multi-level categories (catalog: chart.axes): the outer levels get rows of their own, every name
            // centered over its group; with c:noMultiLvlLbl the names join the label of their group's first category
            // as further lines (measured: "Q1" over "2023").
            if (outerLevels.Count > 0 && !leveled)
                layout.Labels = layout.Labels.Select((label, i) => string.Join("\n",
                    new[] { label }.Concat(outerLevels.Select(level => level.ElementAtOrDefault(i) ?? "").Where(n => n.Length > 0)))).ToList();
            else if (outerLevels.Count > 0)
                layout.Levels = LevelsOf(layout, withNames);
            layout.Align = ChartModel.Val(layout.Axis.Element, "lblAlgn") ?? "ctr";
            TakeDates(layout, withNames);
            layout.MaxLabelWidth = layout.Labels.Count == 0 ? 0 : layout.Labels.Max(l => l.Split('\n').Max(line => Width(line, layout.Style)));
            layout.Names = layout.Labels;
        }

        // A value axis deleted beside another of its direction takes that one's scale, which spans the series of both;
        // where both are deleted they take the first's (measured with docx/local/csx-*: columns on the primary axes, a
        // line on secondary ones, LibreOffice's extras-layout/tdf138773: with the secondary value axis deleted the
        // primary one runs to 4500 for line values up to 3861, with the primary one deleted the secondary to 2500 for
        // columns up to 1925 and a line up to 1287, with both deleted the line on the columns' 0 to 2500; both shown,
        // each its own).
        // So do those of points, whose second axis along the chart is seldom shown (measured: xlsx/print/k-mixed).
        foreach (var direction in axes.Where(a => a.Axis.IsValue).GroupBy(a => a.Axis.Horizontal))
        {
            var pair = direction.ToList();
            if (pair.Count != 2 || pair.All(a => a.Visible))
                continue;
            var (leader, follower) = pair[1].Visible ? (pair[1], pair[0]) : (pair[0], pair[1]);
            leader.RangeGroups = [.. leader.Groups, .. follower.Groups];
            follower.ScaledWith = leader;
        }

        // Over a data table the points of lines and areas stand in the middle of its columns, whatever the chart says.
        var table = BuildDataTable(groups, axes);
        foreach (var layout in axes.Where(a => table != null && !a.Axis.IsValue))
            layout.Between = true;

        // Axis titles take their room from the outer plot area, at the edge of their axis; one on the left shares it
        // with a data table's name column (powertools/CU008 as flat columns, docx/local/d3t-flat: the table and the
        // plot stand where they stand without the title).
        var (titles, lettered) = (new List<(AxisLayout Axis, AxisTitle Title)>(), new HashSet<string>());
        // A plot area placed by hand with its labels replaces the automatic one, and so does one without them that has no room for them where it stands.
        var (placed, inner, room) = (ManualOuterPlot(), ManualPlot(), outer);
        var high = placed?.H;
        var (told, labelled) = (placed, placed);
        if (inner is { } given)
        {
            (var whole, labelled) = Labelled(given, room, axes, table);
            told = whole;
            if (!near && IntoChart(whole) is var held && held != whole)
            {
                (placed, labelled, inner, high) = (held, held, null, room.H);
                if (table != null)
                    NameRows(table, width / 3);
            }
        }
        var untitled = labelled is { } area ? Placed(area, axes, titles) : outer;
        outer = labelled != null ? untitled : SeatTitles(axes, outer, titles, lettered);
        if (table is { Apart: true } && inner == null)
            outer = AboveTable(table, outer, untitled, lettered, placed);

        var plot = inner ?? outer;
        var beneath = plot;
        // Bubbles measure against the smaller side of an automatic plot area with its labels and 6 pt around them, wherever this one is placed, or of the
        // box that one placed by hand is moved in (measured in Excel, titles of axes do not count in PowerPoint either: xlsx/print/c-placed).
        bubbleReference = ManualPlot() != null && placed is { } moved ? Math.Min(moved.W, moved.H) : Math.Min(room.W, room.H) + 2 * EdgeGap;
        if (Excel)
            plot = ExcelPlot(untitled, outer, axes);
        for (var pass = 0; pass < 3 && !Excel && inner == null; pass++)
        {
            // An axis of values divides the plot area before the labels take their room.
            ScaleValueAxes(axes, plot, ex == null ? ((placed ?? outer).W, high ?? outer.H) : null);
            var next = ex != null
                ? ExInnerPlot(outer, axes, legend is { Position: "t", Overlay: false })
                : InnerPlot(outer, untitled, lettered, axes, plot, table, placed);
            beneath = next;
            if (Mixed)
                next = SharedPlot(next, outer, axes);
            if (Math.Abs(next.W - plot.W) < 0.01 && Math.Abs(next.H - plot.H) < 0.01)
            {
                plot = next;
                break;
            }
            plot = next;
        }
        if (ex == null)
        {
            foreach (var layout in axes.Where(a => !near && a.Axis.IsValue && a.ScaledWith == null))
                TakeEverySecond(layout, plot.W);
            foreach (var layout in axes.Where(a => a.ScaledWith != null))
                (layout.Scale, layout.Labels) = (layout.ScaledWith!.Scale, layout.ScaledWith.Labels);
        }

        foreach (var layout in axes)
        {
            var horizontal = layout.Axis.Horizontal;
            (layout.Start, layout.End) = horizontal ? (plot.X, plot.Right) : (plot.Bottom, plot.Y);
            if (layout.Axis.Reversed)
                (layout.Start, layout.End) = (layout.End, layout.Start);
            if (layout is { Dates: not null, HasLabels: false })
                FitBareDates(layout, Math.Abs(layout.End - layout.Start));
        }

        var svg = new StringBuilder();
        // The outline of the plot area lies over the gridlines (measured: xlsx/print/c-outlines).
        string Ground(bool filled, bool lined) => Area(model.PlotArea?.Element(Ns.C + "spPr"), plot, snap: false, defaultFill: legacy != null ? LegacyPlotArea() : null, pixelOutline: PixelOutline.Within, filled: filled, lined: lined);
        if (Mixed && Math.Min(outer.W, outer.H) is var side)
            told = new Box(plot.X, plot.Y, side, side);
        svg.Append(Mark(ChartPartKind.PlotArea, Ground(true, !Classic) + Body(told ?? outer), plot));
        foreach (var layout in axes.Where(a => a.Visible || a.Axis.MajorGridlines != null))
            svg.Append(Gridlines(layout, axes, plot));
        var net = Mixed && Nets is { Count: > 0 } nets ? Net(nets, inner != null ? outer : NetRoom(beneath, outer, axes)) : null;
        svg.Append(net?.Lines);
        if (Classic)
            svg.Append(Ground(false, true));

        // The lines of axes lie over the bars and areas that stand on them, under lines, points and trend lines (measured in Excel).
        var lined = Classic ? new HashSet<AxisLayout>() : null;
        void AxisLinesOf(ChartGroup group)
        {
            foreach (var layout in axes.Where(a => a.Visible && group.AxisIds.Contains(a.Axis.Id) && lined?.Add(a) == true))
                svg.Append(AxisLine(layout, axes, plot));
        }

        foreach (var group in Mixed ? model.Groups : groups)
        {
            // Pies and nets are drawn in their turn among the others.
            if (IsRound(group) && Mixed)
            {
                svg.Append(group.IsPie ? Shadowed(() => Pie(group, plot)) : net?.Series([group]));
                continue;
            }
            var categoryAxis = axes.FirstOrDefault(a => !a.Axis.IsValue && group.AxisIds.Contains(a.Axis.Id));
            var valueAxis = axes.FirstOrDefault(a => a.Axis.IsValue && group.AxisIds.Contains(a.Axis.Id) && a != categoryAxis);
            if (valueAxis == null)
                continue;
            SeriesFrame frame;
            if (group.IsScatter)
            {
                var xAxis = onNames.TryGetValue(group, out var names)
                    ? new AxisLayout { Axis = names.Axis, Groups = [group], Style = names.Style, Among = names, Start = names.Start, End = names.End }
                    : axes.FirstOrDefault(a => a.Axis.IsValue && group.AxisIds.Contains(a.Axis.Id) && a.Axis.Horizontal);
                var yAxis = axes.FirstOrDefault(a => a.Axis.IsValue && group.AxisIds.Contains(a.Axis.Id) && !a.Axis.Horizontal);
                if (xAxis == null || yAxis == null)
                    continue;
                frame = ScatterFrame(xAxis, yAxis);
                AxisLinesOf(group);
                svg.Append(string.Concat(group.Series.Select(s => Part(s, -1, ErrorBarLines(group, s, frame, plot)))));
                svg.Append(Shadowed(() => Scatter(group, xAxis, yAxis), group.IsBubble ? plot : null));
            }
            else
            {
                if (categoryAxis == null)
                    continue;
                frame = CategoryFrame(categoryAxis, valueAxis);
                // Error bars lie under lines and markers but over bars and areas.
                var errorBars = string.Concat(group.Series.Select(s => Part(s, -1, ErrorBarLines(group, s, frame, plot, categoryAxis))));
                if (group.IsLine)
                {
                    AxisLinesOf(group);
                    svg.Append(errorBars);
                }
                if (group.IsBar) svg.Append(ExcelBars(() => Shadowed(() => Bars(group, categoryAxis, valueAxis), plot)));
                else if (group.IsArea) svg.Append(Shadowed(() => Areas(group, categoryAxis, valueAxis), plot));
                else if (group.IsLine) svg.Append(Shadowed(() => Lines(group, categoryAxis, valueAxis)));
                if (!group.IsLine)
                {
                    svg.Append(errorBars);
                    if (!groups.SkipWhile(g => g != group).Skip(1).Any(g => (g.IsBar || g.IsArea) && g.AxisIds.Any(group.AxisIds.Contains)))
                        AxisLinesOf(group);
                }
            }
            foreach (var series in group.Series)
                svg.Append(Part(series, -1, Trendlines(group, series, frame, plot)));
        }
        // The plot of an Office 2016 chart, laid out on its frame's axes.
        if (exAxisPlot != null)
            svg.Append(ExcelBars(() => exAxisPlot(axes, plot)));

        foreach (var layout in axes.Where(a => a.Visible && lined?.Contains(a) != true))
            svg.Append(AxisLine(layout, axes, plot));
        foreach (var layout in axes.Where(a => a.HasLabels))
        {
            Broke(layout);
            svg.Append(Mark(ChartPartKind.Axis, ex != null ? ExAxisLabels(layout, plot) : AxisLabels(layout, axes, plot), layout.Axis.Id));
        }
        foreach (var layout in axes.Where(a => a.Unit != null))
        {
            var (left, right, top, bottom) = LabelEdges(layout, axes, plot);
            svg.Append(UnitLabelMarkup(layout, layout.Side switch { "l" => left, "r" => right, "t" => top, _ => bottom }, plot));
        }
        svg.Append(net?.Axis);
        if (table != null)
            svg.Append(Mark(ChartPartKind.DataTable, DrawDataTable(table, plot)));
        foreach (var (layout, axisTitle) in titles)
        {
            var b = axisTitle.Box;
            axisTitle.Box = layout.Axis.Horizontal ? b with { X = plot.X + (plot.W - axisTitle.Room.W) / 2 } : b with { Y = plot.Y + (plot.H - axisTitle.Room.H) / 2 };
            svg.Append(DrawAxisTitle(layout, axisTitle));
        }
        return svg.ToString();
    }

    /// <summary>
    /// Seats the titles of axes and the labels of their units at the edges of the plot area's box, each on the side of its axis, and returns
    /// the box that they leave. Of two on one side that of the second axis is the outer one.
    /// </summary>
    /// <param name="axes">The axes in the order of the file.</param>
    /// <param name="outer">The box with them.</param>
    /// <param name="titles">Takes the titles, which stand along their sides once the plot area is known.</param>
    /// <param name="lettered">Takes the sides where some stand.</param>
    /// <param name="seen">The side of each axis in a chart in space, if not that of the axis.</param>
    Box SeatTitles(List<AxisLayout> axes, Box outer, List<(AxisLayout Axis, AxisTitle Title)> titles, HashSet<string> lettered, Func<AxisLayout, string>? seen = null)
    {
        var (untitled, bleed) = (outer, Excel ? ExcelNumberBleed : 0);
        seen ??= layout => layout.Axis.TitleSide;
        foreach (var layout in Enumerable.Reverse(axes))
        {
            if (BuildAxisTitle(layout.Axis) is not { } axisTitle)
                continue;
            layout.Titled = true;
            var b = axisTitle.Box;
            var side = seen(layout);
            if (!lettered.Add(side))
                outer = Without(outer, side, UnitGap);
            var room = side is "l" or "r" ? axisTitle.Room.W : axisTitle.Room.H;
            if (ex != null && slide.Presentation.Word)
            {
                // Office 2016 charts in Word: the title's lines at the edge, the axis's labels their height and 6.6 pt
                // further in (measured with docx/local/wfl-at, wfl-at14, wfl-atc: titles of 10 and 14 pt beside a
                // waterfall).
                var lines = axisTitle.Text.Height;
                (b, room) = (layout.Axis.Horizontal ? b with { H = lines } : b with { W = lines }, lines + (Excel && !layout.HasLabels ? 0.1 : 6.6));
            }
            axisTitle.Box = side switch
            {
                "l" => b with { X = outer.X - bleed },
                "r" => b with { X = outer.Right - (ex == null ? room : b.W) + bleed },
                "t" => b with { Y = outer.Y - bleed },
                _ => b with { Y = outer.Bottom - (ex == null ? room : b.H) + bleed },
            };
            outer = Without(outer, side, room);
            titles.Add((layout, axisTitle));
        }
        if (ex != null)
            return outer;
        // The label of a unit may be as large as the room that the title of its axis leaves, whatever titles the others have
        // (measured on long texts in letters of 6 to 24 pt: xlsx/print/c-longtexts).
        foreach (var layout in axes.Where(a => a.Visible))
        {
            var most = titles.Find(t => t.Axis == layout).Title?.Room is { } own ? Without(untitled, seen(layout), (seen(layout) is "l" or "r" ? own.W : own.H) + UnitGap) : untitled;
            layout.Unit = UnitBlock(layout.Axis, most.W, most.H);
        }
        // The label of a unit takes its room like a title of the axis, on the axis's own side wherever its labels are, 6 pt
        // from a title or another one there (measured: xlsx/print/c-turnedtexts, c-axissides).
        foreach (var layout in axes.Where(a => a.Unit != null))
        {
            var side = seen(layout);
            outer = Without(outer, side, (lettered.Add(side) ? 0 : UnitGap) + (side is "l" or "r" ? layout.Unit!.Bounds.W : layout.Unit!.Bounds.H));
        }
        return outer;
    }

    /// <summary>A side of the plot area as it is seen: from behind the left one is on the right.</summary>
    static string Seen(string side, bool behind) => !behind ? side : side switch { "l" => "r", "r" => "l", _ => side };

    // ---------------------------------------------------------------- data table

    /// <summary>How far a table that holds the names of its axis reaches past the left and the bottom edge of the plot area's box, but over a title.</summary>
    const double DataTableBleed = 6;

    /// <summary>A data table below the plot area (catalog: chart.dataTable).</summary>
    sealed class DataTableLayout
    {
        public required XElement Element { get; init; }
        public required TextStyle Style { get; init; }
        public required AxisLayout Category { get; init; }
        public required List<(ChartGroup Group, ChartSeries Series)> Rows { get; init; }

        /// <summary>
        /// Whether it stands by itself below the axes and their labels, with columns from the left end of the plot area to its right
        /// one; else its columns are those of the categories, whose names it shows instead of their axis.
        /// </summary>
        public required bool Apart { get; init; }

        /// <summary>The names of its columns.</summary>
        public required List<string> Columns { get; init; }

        /// <summary>Where a table by itself begins, and where its columns begin and end.</summary>
        public double Top { get; set; }
        public (double Left, double Right)? Across { get; set; }

        /// <summary>How many characters a cell has room for (see FitDataTable).</summary>
        public int Letters { get; set; } = int.MaxValue;

        /// <summary>The height of a series' row of one line and that of the names above them, and from one line to the next.</summary>
        public required (double Series, double Names) RowHeight { get; init; }
        public required double LineStep { get; init; }
        /// <summary>Every series name broken into the lines of the name column.</summary>
        public List<List<string>> Names { get; set; } = [];
        public double NameWidth { get; set; }
        public required bool Keys { get; init; }
        /// <summary>Half of the keys' room, before the names: line keys are as wide as in a legend, and every name then starts after one.</summary>
        public double Key { get; init; }
        /// <summary>The category names of the header row broken into the width of their columns (see FitDataTable), and those that are cut short.</summary>
        public List<List<string>> Header { get; set; } = [];
        public HashSet<int> Cut { get; } = [];

        /// <summary>
        /// Whether those names hang from their row's upper edge, a third of the ascent of the axis's own letters below it, as they do under a box in space, instead of
        /// standing in its middle (measured in all three programs on names of one to five lines, in Excel in letters of 8 to 14 pt: xlsx/print/c-datatables).
        /// </summary>
        public bool Hanging { get; set; }

        public double HeaderHeight => RowHeight.Names + (Header.Count == 0 ? 0 : Header.Max(h => h.All(line => line.Length == 0) ? 0 : h.Count) - 1) * LineStep;

        public double SeriesHeight(int row) => RowHeight.Series + (Names[row].Count - 1) * LineStep;

        /// <summary>The header row and one row per series, each taller by a line for every further line of its names.</summary>
        public double Height => HeaderHeight + Enumerable.Range(0, Rows.Count).Sum(SeriesHeight);
    }

    /// <summary>
    /// The insets of a data table's cells (measured in Excel and PowerPoint with letters of 8 to 18 pt: xlsx/print/c-datatables):
    /// above and below the text together, beside the names before them and together, more where there are no keys, and how much
    /// higher than in the middle of its cell the name of a series stands.
    /// </summary>
    const double DataTableRow = 3.37, DataTableName = 0.37, DataTableRest = 3, DataTableBare = 1.5, DataTableRise = 0.12;

    /// <summary>
    /// The data table of c:dTable. It takes the place of the names of categories that run along the bottom; under bars, whose names stand
    /// beside them, and under an axis of dates, whose labels are days and not the points, it stands by itself (measured in all three
    /// programs: xlsx/print/c-datatables). The name column holds the widest series name and the room of its key, at most a third of the chart's width, of which 1.5 pt stay free as in a legend: longer names
    /// break between words, every further line making their row a line taller (measured: local/dtable, dtable2 with chart
    /// widths of 400 to 900 pt, xlsx/print/c-datatables).
    /// </summary>
    DataTableLayout? BuildDataTable(List<ChartGroup> groups, List<AxisLayout> axes)
    {
        if (axes.Find(a => !a.Axis.IsValue && a.Visible) is not { } category)
            return null;
        return BuildDataTable(category, groups.Where(g => !g.IsScatter).SelectMany(TableRows).ToList(), !category.Axis.Horizontal);
    }

    /// <summary>
    /// Whether the series of a group are seen one above the other from the bottom up: those of stacked columns, lines and areas and those of bars side by side,
    /// unless their categories run down from the top, but not those of stacked bars.
    /// </summary>
    bool SeenUpward(ChartGroup group) => group.IsBar && group.Horizontal
        ? !group.Stacked && !model.Axes.Any(a => !a.IsValue && a.Reversed && group.AxisIds.Contains(a.Id))
        : group.Stacked;

    /// <summary>The rows a group takes in a data table from the top, its series as they are seen (measured in all three programs on 16 kinds: xlsx/print/c-datatables).</summary>
    IEnumerable<(ChartGroup Group, ChartSeries Series)> TableRows(ChartGroup group) =>
        (SeenUpward(group) ? group.Series.AsEnumerable().Reverse() : group.Series).Select(s => (group, s));

    /// <summary>The data table of c:dTable for the given category axis and its series, or null without one.</summary>
    /// <param name="apart">Whether it stands by itself also where the categories are names.</param>
    DataTableLayout? BuildDataTable(AxisLayout category, List<(ChartGroup Group, ChartSeries Series)> rows, bool apart)
    {
        if (model.PlotArea?.Element(Ns.C + "dTable") is not { } element)
            return null;
        var style = Style(element.Element(Ns.C + "txPr"), "dataTable");
        var keys = model.Says(element, "showKeys");
        var lineHeight = LineHeight(style);
        var key = !keys ? 0 : rows.Any(r => LineKey(r.Group, r.Series)) ? LegendLineKey : LegendKey * lineHeight;
        apart |= category.Dates != null;
        category.InTable = !apart;
        // By itself it tells the names as their cells do, not in the format of the axis.
        var told = apart ? rows.Select(r => r.Series.Listed?.Names ?? r.Series.Categories).FirstOrDefault(n => n.Count > 0) : null;
        var table = new DataTableLayout
        {
            Element = element,
            Style = style,
            Category = category,
            Rows = rows,
            Apart = apart,
            Columns = told ?? [.. category.Labels.Take(category.Categories)],
            // The names of the categories keep a third of the ascent of the axis's own letters from the plot area (measured in 14 fonts: xlsx/print/c-datatables).
            RowHeight = (lineHeight + DataTableRow, lineHeight + (apart ? 0 : Ascent(category.Style) / 3)),
            LineStep = LineStep(style),
            Keys = keys,
            Key = key,
        };
        // The names of the series take at most a third of the chart's width, or of that of a plot area placed by hand.
        NameRows(table, (ManualOuterPlot()?.W ?? width) / 3);
        return table;
    }

    /// <summary>Breaks the names of the series in a data table into a column that is no wider than told; where none of their letters has room there they stay whole.</summary>
    void NameRows(DataTableLayout table, double most)
    {
        var room = most - 2 * table.Key - LegendTextRest;
        table.Names = table.Rows.Select(r => WrapLabel(Pieces(r.Series.Name), table.Style, room > 0 ? room : double.PositiveInfinity)).ToList();
        var widest = table.Names.Count == 0 ? 0 : table.Names.Max(lines => lines.Max(l => Width(l, table.Style)));
        table.NameWidth = Math.Min(most, widest + 2 * table.Key + DataTableRest + (table.Keys ? 0 : DataTableBare));
    }

    /// <summary>
    /// Breaks the names of the categories in the first row, between letters where a word is wider than its column. Their width is that of the
    /// columns of a plot area without the room of the labels beside it, which stand over the names of the series, but not less than a line
    /// of the axis's own letters is high. Where it would be, as many columns count as together are as wide as that line is high, and if the widest word fits
    /// them, the names run into each other (measured in Excel on names of graded widths in 54 fonts, with labels of all widths, with none and
    /// at the other side, in letters of 14 to 28 pt under an axis of 10 pt, and in tables of up to 40 columns: xlsx/print/c-datatables). In a table by itself
    /// the names are 12 pt less wide than all of the columns, however narrow that is. Of names longer than half of the plot area's box is
    /// high the last line that fits ends in an ellipsis.
    /// <para>
    /// A cell shows as many characters of a number as its share of all digits that fit the whole width, whatever its own width
    /// and that of the characters are, and none where that is less than one: numbers in General are rounded to them, others are cut (measured on 160 tables of 1 to 40 columns
    /// in charts 110 to 590 pt wide, with letters of 8 to 18 pt in eight fonts: xlsx/print/c-datatables).
    /// </para>
    /// </summary>
    /// <param name="width">The width of all columns.</param>
    /// <param name="high">The height of the plot area with its labels and the table.</param>
    /// <param name="whole">The width the characters of the numbers share.</param>
    void FitDataTable(DataTableLayout table, double width, double high, double whole)
    {
        var (names, style, line) = (table.Columns, table.Style, LineHeight(table.Style));
        var column = Math.Max(1, (width - (table.Apart ? 12 : 0)) / Math.Max(1, names.Count));
        var limit = column;
        if (!table.Apart && names.Count > 0)
        {
            // The axis tells with its own letters how many columns a name has: one where the widest word fits that, else as many as its line needs upright.
            var (own, least) = (table.Category.Style, LineHeight(table.Category.Style));
            double Widest(TextStyle letters) => 1.002 * names.Max(name => Word(name, letters));
            var (word, room) = (Widest(style), Widest(own) <= column ? column : column * Math.Ceiling(least / column));
            limit = width <= 0 ? double.PositiveInfinity : word <= room ? column * Math.Max(1, Math.Ceiling(word / column)) : Math.Max(column, least);
        }
        table.Letters = (int)Math.Clamp(whole / Width("0", style) / Math.Max(1, names.Count), 0, 1000);
        var most = (int)Math.Max(1, high / 2 / line);
        table.Cut.Clear();
        table.Header = [.. names.Select((name, i) =>
        {
            var lines = WrapLabel(Pieces(name), style, limit);
            if (lines.Count <= most)
                return lines;
            table.Cut.Add(i);
            return [.. lines.Take(most - 1), ShortLine(lines[most - 1], style, limit)];
        })];
    }

    /// <summary>
    /// Stands a table by itself at the bottom of the plot area's box, 6 pt above a title or a label there, and returns the box that is left
    /// for the plot area and its labels, 6 pt above the table, whose name column begins at the left edge whatever title stands there.
    /// </summary>
    /// <param name="outer">The box without the titles of the axes and the labels of their units.</param>
    /// <param name="untitled">The box with them.</param>
    /// <param name="lettered">The sides where some stand; the table's becomes one of them.</param>
    /// <param name="placed">The plot area with its labels as it is placed by hand, or moved into the chart.</param>
    /// <param name="wide">The width that the names of the categories share, if not that of the columns.</param>
    Box AboveTable(DataTableLayout table, Box outer, Box untitled, HashSet<string> lettered, Box? placed = null, double? wide = null)
    {
        FitDataTable(table, wide ?? untitled.Right - untitled.X - table.NameWidth, outer.H, untitled.W);
        table.Top = outer.Bottom - (lettered.Add("b") ? 0 : UnitGap) - table.Height;
        // In a plot area placed by hand with its labels the columns are as wide as the plot, in one without them that was moved into the chart they reach the ends of its box.
        var whole = placed ?? untitled;
        table.Across = ManualOuterPlot() == null ? (whole.X + table.NameWidth, whole.Right) : null;
        return outer with { H = Math.Max(1, table.Top - UnitGap - outer.Y) };
    }

    /// <summary>Text broken between words into lines of at most the given width (a longer word keeps a line of its own).</summary>
    List<string> WrapWords(string text, TextStyle style, double limit)
    {
        var lines = new List<string>();
        foreach (var paragraph in text.Split('\n'))
        {
            var line = "";
            foreach (var word in paragraph.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                var candidate = line.Length == 0 ? word : line + " " + word;
                if (line.Length > 0 && Width(candidate, style) > limit)
                {
                    lines.Add(line);
                    line = word;
                }
                else
                    line = candidate;
            }
            lines.Add(line);
        }
        return lines;
    }

    string DrawDataTable(DataTableLayout table, Box plot)
    {
        if (table.Header.Count == 0)
            FitDataTable(table, plot.W, height, plot.W);
        var svg = new StringBuilder();
        var style = table.Style;
        var (count, start) = (table.Columns.Count, table.Apart ? table.Top : plot.Bottom);
        var (first, right) = table.Across ?? (plot.X, plot.Right);
        // The columns of a reversed axis run from the right, those of bars, too.
        var backwards = table.Category.Axis.Reversed;
        double Edge(int i) => table.Apart ? first + (right - first) * (backwards ? count - i : i) / Math.Max(1, count) : table.Category.Boundary(i);
        // Row edges: the header row, then the series rows.
        var edges = new List<double> { start, start + table.HeaderHeight };
        for (var r = 0; r < table.Rows.Count; r++)
            edges.Add(edges[^1] + table.SeriesHeight(r));
        var (top, rowsTop, bottom) = (edges[0], edges[1], edges[^1]);
        var left = first - table.NameWidth;
        // The borders are lines of their own over gray ones (measured, tdf137691_dataTable: #898989 where the table has no c:spPr).
        var own = table.Element.Element(Ns.C + "spPr")?.Element(Ns.A + "ln");
        var line = legacy != null
            ? OutlineReader.Merge(own != null ? [LegacyTableLine(), (own, colors)] : [LegacyTableLine()])
            : own != null ? OutlineReader.Merge([(own, colors)]) : new Outline(9525, new SolidFill(RgbColor.FromHex("D9D9D9")), "solid", "flat", "round", 8, "sng");
        if (line is { Visible: true })
        {
            if (model.Says(table.Element, "showOutline"))
            {
                svg.Append(GridLine(line, first, top, right, top));
                svg.Append(GridLine(line, right, top, right, bottom));
                svg.Append(GridLine(line, left, bottom, right, bottom));
                svg.Append(GridLine(line, left, rowsTop, left, bottom));
                svg.Append(GridLine(line, left, rowsTop, first, rowsTop));
                svg.Append(GridLine(line, first, top, first, rowsTop));
            }
            if (model.Says(table.Element, "showHorzBorder"))
            {
                for (var r = 1; r <= table.Rows.Count; r++)
                    svg.Append(GridLine(line, left, edges[r], right, edges[r]));
            }
            if (model.Says(table.Element, "showVertBorder"))
            {
                for (var i = 0; i < count; i++)
                    svg.Append(GridLine(line, Edge(backwards ? i + 1 : i), top, Edge(backwards ? i + 1 : i), bottom));
            }
        }

        // The baseline of line k of n lines in the middle of a row, and the middle of the first.
        double Baseline(int row, int k, int n) => CenteredBaseline(style, FirstLine(row, n)) + k * table.LineStep;
        double FirstLine(int row, int n) => (edges[row] + edges[row + 1] - (n - 1) * table.LineStep) / 2;
        var hung = top + Ascent(table.Category.Style) / 3 + 0.46 + LineHeight(style) / 2;
        // Category names in the header row (each line centered in its column), then a row per series: key and name
        // (further lines of a long name centered under its widest line), values centered in their cells.
        for (var i = 0; i < count && i < table.Header.Count; i++)
        {
            var center = (Edge(i) + Edge(i + 1)) / 2;
            var lines = table.Header[i];
            // The ellipsis of a name cut short hangs over.
            for (var k = 0; k < lines.Count; k++)
                svg.Append(Written(lines[k], style, center - Width(k == lines.Count - 1 && table.Cut.Contains(i) ? lines[k][..^1] : lines[k], style) / 2, table.Hanging ? CenteredBaseline(style, hung) + k * table.LineStep : Baseline(0, k, lines.Count)));
        }
        for (var r = 0; r < table.Rows.Count; r++)
        {
            var (group, series) = table.Rows[r];
            var names = table.Names[r];
            if (table.Keys)
            {
                var (entry, key) = (Entry(group, series, -1, series.Name), LegendKey * LineHeight(style));
                // Beside keys of lines those of columns are as long, as in a legend.
                var wide = Classic && !entry.LineKey && !entry.Circle && table.Key > key ? 2 * LegendLineHalf : key;
                var middle = left + (entry.LineKey || wide > key ? LegendLineKey : key) + LabelKeyShift;
                svg.Append(Key(entry, style, FirstLine(r + 1, names.Count) - DataTableRise, (middle - LegendLineHalf, middle + LegendLineHalf), middle, (middle - wide / 2, wide)));
            }
            var nameLeft = left + 2 * table.Key + DataTableName + (table.Keys ? 0 : DataTableBare);
            var widest = names.Max(l => Width(l, style));
            for (var k = 0; k < names.Count; k++)
                svg.Append(Written(names[k], style, nameLeft + (widest - Width(names[k], style)) / 2, Baseline(r + 1, k, names.Count) - DataTableRise));
            for (var i = 0; i < count; i++)
            {
                if ((series.Listed?.Values ?? series.Values).ElementAtOrDefault(i) is not { } v)
                    continue;
                var format = (series.Listed?.Formats ?? series.ValueFormats).GetValueOrDefault(i) ?? series.FormatCode;
                var value = NumberFormat.Format(v, format, culture, model.Date1904, table.Letters);
                var middle = (Edge(i) + Edge(i + 1)) / 2;
                svg.Append(Written(value, style, middle - Width(value, style) / 2, Baseline(r + 1, 0, 1)));
            }
        }
        return svg.ToString();
    }

    /// <summary>A box without so much of it at one of its sides.</summary>
    static Box Without(Box box, string side, double room) => side switch
    {
        "l" => box with { X = box.X + room, W = Math.Max(1, box.W - room) },
        "r" => box with { W = Math.Max(1, box.W - room) },
        "t" => box with { Y = box.Y + room, H = Math.Max(1, box.H - room) },
        _ => box with { H = Math.Max(1, box.H - room) },
    };

    /// <summary>The axes that are shown in the order in which their labels stand on a side of the plot area: those of categories next to it (measured in Excel on bars and lines with two pairs of axes: xlsx/print/c-axissides).</summary>
    static IEnumerable<AxisLayout> Outwards(IEnumerable<AxisLayout> axes) => axes.Where(a => a.Visible).OrderBy(a => a.Axis.IsValue);

    /// <summary>
    /// How far the labels of an axis reach from the plot area. The second axis on a side stands with its line, its marks and its
    /// labels, if it has any, beyond the labels of the first (measured in Excel, PowerPoint and Word: xlsx/print/c-axissides).
    /// </summary>
    /// <param name="depths">How far those of the axes before it reach, by their sides.</param>
    double Depth(AxisLayout layout, Dictionary<string, double> depths)
    {
        layout.Beyond = !layout.Inside && depths.TryGetValue(layout.Side, out var before) ? before + LabelColumnGap : 0;
        if (layout.Inside || !layout.HasLabels)
            return layout.Beyond;
        return depths[layout.Side] = layout.Beyond + LabelExtent(layout) + LabelGap(layout);
    }

    /// <summary>The plot area inside the axis labels (PowerPoint's inner plot area) for an automatic layout.</summary>
    /// <param name="outer">The room of the plot area without the titles of the axes, the labels of their units and a table by itself.</param>
    /// <param name="untitled">That room with them.</param>
    /// <param name="lettered">The sides on which such ones stand.</param>
    /// <param name="previous">The plot area of the pass before.</param>
    /// <param name="table">The data table, if there is one.</param>
    /// <param name="placed">The plot area with its labels as it is placed by hand (see <see cref="Placed"/>): where no labels stand the inner one reaches its edges.</param>
    Box InnerPlot(Box outer, Box untitled, HashSet<string> lettered, List<AxisLayout> axes, Box previous, DataTableLayout? table, Box? placed = null)
    {
        var edge = placed ?? outer;
        double left = edge.X, top = edge.Y, right = edge.Right, bottom = edge.Bottom;
        var edges = new HashSet<string>();
        // How far the labels on a side reach from the plot area, and how far into the margin.
        var (depths, bleeds) = (new Dictionary<string, double>(), new Dictionary<string, double>());
        void Keep(string side, double room)
        {
            switch (side)
            {
                case "l": left = Math.Max(left, outer.X + room); break;
                case "r": right = Math.Min(right, outer.Right - room); break;
                case "b": bottom = Math.Min(bottom, outer.Bottom - room); break;
                case "t": top = Math.Max(top, outer.Y + room); break;
            }
        }
        if (table is { Apart: false })
        {
            // The data table reaches 6 pt past the bottom of the plot area, but over a title; its name column ends at the plot's left.
            var beside = new Dictionary<string, double>();
            foreach (var layout in Outwards(axes))
                Depth(layout, beside);
            FitDataTable(table, previous.W - beside.GetValueOrDefault("l") - LabelColumnGap, outer.H,
                outer.W - DataTableBleed * (1 + lettered.Count(side => side is "l" or "r")) - axes.Where(a => a.HasLabels && !a.Axis.Horizontal).Sum(a => a.MaxLabelWidth) + 0.55);
            edges.Add("b");
            bottom = outer.Bottom + (lettered.Contains("b") ? 0 : DataTableBleed) - table.Height;
            left = Math.Max(left, untitled.X + DataTableBleed + table.NameWidth);
            // The names of a second axis of categories stand below it.
            depths["b"] = table.Height - LabelColumnGap;
        }
        foreach (var layout in Outwards(axes))
        {
            if (!layout.HasLabels)
            {
                if (!layout.InTable)
                    Depth(layout, depths);
                // An axis of categories without labels keeps a third of their ascent from a title, a table by itself or the edge of a
                // plot area placed by hand (measured with letters of 10 and 20 pt: xlsx/print/c-axissides).
                if (!layout.Axis.IsValue && !layout.InTable && (placed != null || lettered.Contains(layout.Side)))
                    Keep(layout.Side, Ascent(layout.Style) / 3 - (placed != null ? EdgeGap : 0));
                continue;
            }
            var set = near && layout.Dates == null && layout.Levels.Count == 0;
            var names = NamesAt(layout) || layout.Dates != null;
            var along = layout.Axis.Horizontal ? previous.W : previous.H;
            // Beside bars over a table by itself half of the room without the names of its series is theirs (measured: xlsx/print/c-datatables).
            var most = NamesRoom(layout, axes, table is { Apart: true } && !layout.Axis.Horizontal ? Without(outer, "l", table.NameWidth) : outer);
            if (layout.Dates != null)
                FitDates(layout, layout.FlatLength ?? along, most);
            else if (set)
                SetNear(layout, along, most);
            else if (names)
                FitNames(layout, layout.FlatLength ?? along, most);
            else
                FitLabels(layout, along);
            layout.Inside = LabelsInside(layout, axes);
            if (layout.Inside)
                continue;
            if (!names && !layout.Axis.IsValue && !layout.Axis.Horizontal && layout.Rotation == 0 && layout.Levels.Count == 0)
                WrapVerticalLabels(layout, axes, outer.W, previous.H);
            if (!names && slide.Presentation.Word)
                WrapTurnedLabels(layout, outer.H / 2);
            edges.Add(layout.Side);
            var depth = Depth(layout, depths);
            if (!bleeds.TryGetValue(layout.Side, out var bleed))
                bleeds[layout.Side] = bleed = lettered.Contains(layout.Side) ? -TitlePaddingY : VerticalLevels(layout) > 0 ? LevelBleed : LabelBleed;
            Keep(layout.Side, depth - bleed);
        }

        // Value labels centered on the outermost ticks may reach past the outer edge: by 6 pt above and below it.
        foreach (var layout in axes.Where(a => a.HasLabels && a.Axis.IsValue && a.Labels.Count > 0))
        {
            var (beginning, end) = NumberReach(layout);
            if (layout.Axis.Horizontal)
            {
                if (!edges.Contains("r")) right = Math.Min(right, outer.Right - end);
                // Measured in Excel: "-50" and "0,01" below bars whose names stand inside the plot begin where the
                // plot would, as does "0,000000" beside short names; so do numbers wider than the names on slides.
                left = Math.Max(left, outer.X + beginning);
            }
            else
            {
                if (!edges.Contains("t")) top = Math.Max(top, outer.Y + end);
                if (!edges.Contains("b")) bottom = Math.Min(bottom, outer.Bottom - beginning);
            }
        }

        // The labels over a table by itself are chosen as if its names took no room (measured: under five days "01.01." run into each other).
        var open = left;
        if (table is { Apart: true })
            left = Math.Max(left, untitled.X + table.NameWidth);

        // Names of a single level have rules of their own for all of what follows.
        foreach (var layout in axes.Where(a => a.HasLabels && a.NameStep != null))
        {
            layout.FlatLength = layout.Axis.Horizontal ? right - open : bottom - top;
            if (!layout.Inside)
            {
                var room = NamesInside(layout, untitled, new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top)));
                (left, top, right, bottom) = (room.X, room.Y, room.Right, room.Bottom);
            }
        }

        // Horizontal labels centered on the plot edges (midCat categories, dates) stay within the outer edges.
        foreach (var layout in axes.Where(a => a.HasLabels && !a.Inside && a.NameStep == null && a.Rotation == 0 && a.Axis.Horizontal && !a.Axis.IsValue && !a.Between && a.Labels.Count > 0))
        {
            left = Math.Max(left, outer.X + Width(layout.Labels[0], layout.Style) / 2);
            // Empty categories behind the last leave the room of the last that has a name (measured), and dates that of the last shown.
            var last = layout.Labels.Take(Math.Max(1, layout.Labels.Count - layout.Ahead)).Last(label => layout.Dates == null || label.Length > 0);
            right = Math.Min(right, outer.Right - Width(last, layout.Style) / 2);
        }
        // So do the first and the last labelled of categories between ticks, centered on their slots, reaching to 10 pt
        // inside the chart, a point into the plot area's gap (measured with docx/local/csx-*: "2000-01" 33.4 pt wide over
        // slots of 20.3 pt and "2012-13f", the 13th of categories labelled every second one, each 10 pt inside the chart;
        // LibreOffice's extras-layout/tdf138773).
        foreach (var layout in axes.Where(a => a.HasLabels && !a.Inside && a.NameStep == null && a.Rotation == 0 && a.Axis.Horizontal && !a.Axis.IsValue && a.Between
                                               && !a.Axis.Reversed && a.Dates == null && a.Categories > 0 && a.Labels.Count >= a.Categories))
        {
            var slot = previous.W / layout.Slots;
            var skip = Math.Max(1, (int)(ChartModel.Number(layout.Axis.Element, "tickLblSkip") ?? 1));
            var last = (layout.Categories - 1) / skip * skip;
            double Wide(string label) => label.Split('\n').Max(line => Width(line, layout.Style));
            left = Math.Max(left, outer.X - LabelReach + Wide(layout.Labels[0]) / 2 - slot / 2);
            right = Math.Min(right, outer.Right + LabelReach - Wide(layout.Labels[last]) / 2 + (layout.Categories - last - 0.5) * slot);
        }

        // Labels rotated upwards reach left of the first category. Date axes choose their labels for the width without
        // that reach (see FitDates).
        foreach (var layout in axes.Where(a => a.Axis.Horizontal && !a.Axis.IsValue && a.NameStep == null))
            layout.FlatLength = right - (table is { Apart: true } ? open : left);
        foreach (var layout in axes.Where(a => a.HasLabels && !a.Inside && a.NameStep == null && a.Rotation < 0 && a.Axis.Horizontal && a.Labels.Count > 0))
        {
            var angle = -layout.Rotation * Math.PI / 180;
            // Word sets each label as a box whose top right corner sits on its category: the first category stands
            // its label's width across from the outer edge, the last its line's height up from the right one, the edges
            // 10 pt inside the chart for categories between ticks as for flat labels, 11 for those on them (measured by
            // agent AK in Word's PDFs: powertools/CU004-Chart-Cached-Data-04 and libreoffice/tdf82824 at -45 degrees;
            // docx/local/csr-*: tdf138773's labels "2000-01" and "2012-13f" turned under 13 categories labelled every
            // second one; tdf82824's on ticks).
            if (Classic && layout.Rotation == -90)
            {
                // Upright ones stand over their marks and take no room at the ends (measured: xlsx/print/k-dates).
                continue;
            }
            if (slide.Presentation.Word && placed == null)
            {
                var count = Math.Max(1, layout.Categories);
                var into = layout.Between ? LabelReach : 0;
                var first = outer.X - into + Width(layout.Labels[0], layout.Style) * Math.Cos(angle);
                var last = outer.Right + into - LineHeight(layout.Style) * Math.Sin(angle);
                left = Math.Max(left, layout.Between ? (first - right / (2 * count)) / (1 - 1.0 / (2 * count)) : first);
                right = Math.Min(right, layout.Between ? (last - left / (2 * count)) / (1 - 1.0 / (2 * count)) : last);
                continue;
            }
            var n = Math.Max(1, layout.Categories);
            var across = Width(layout.Labels[0], layout.Style) * Math.Cos(angle);
            if (placed == null)
            {
                // PowerPoint measures the first label once, in a slot of the room from the chart's edge (or the legend)
                // to the plot area's right edge, and starts the plot area as far inside the outer edge as the label's
                // width across reaches past the middle of that slot; the line's height takes no part (measured: the
                // plot areas of libreoffice/chart2/tdf106217, local/catwrap-horizontal 3, 5 and 7, local/da-pptx,
                // da-p32 to da-p120, da-w40 and generated/charts 17, 4 to 120 categories, 9 to 18 pt labels 43 to 151
                // pt long, at -45 degrees, within 0.25 pt; the label's corner 2 pt inside the chart missed them by up to
                // 5.8 pt).
                var slot = layout.Between ? (right - outer.X + PlotGap) / n : 0;
                left = Math.Max(left, outer.X + across - slot / 2);
                continue;
            }
            var limit = outer.X + across + LineHeight(layout.Style) / 2 * Math.Sin(angle);
            var needed = layout.Between ? (limit - right / (2 * n)) / (1 - 1.0 / (2 * n)) : limit;
            left = Math.Max(left, needed);
        }
        return new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    /// <summary>
    /// The labels' turn (see <see cref="Rotation"/>); category labels that do not fit their slots on a horizontal axis wrap
    /// at the slot's width where every word fits it, and turn by 45° where a word alone does not (measured: two- to
    /// six-word labels wrap, also in a chart 200 pt short; one word wider than its slot turns all labels; as in 3D).
    /// </summary>
    void FitLabels(AxisLayout layout, double length)
    {
        if (layout.Axis.IsValue || !layout.Axis.Horizontal || layout.Names.Count == 0)
        {
            layout.Rotation = Rotation(layout, length);
            return;
        }
        var style = layout.Style;
        layout.Labels = layout.Names;
        layout.MaxLabelWidth = layout.Names.Max(l => l.Split('\n').Max(line => Width(line, style)));
        if (layout.Levels.Count > 0)
            layout.NameStep = null;
        layout.Rotation = Rotation(layout, length);
        if (layout.Rotation != -45 || HandTurn(layout) != null)
            return;
        var slot = length / Math.Max(1, layout.Slots);
        if (layout.Levels.Count > 0)
        {
            // Names above others stand upright where they do not fit, as many of them as there are lines beside one another (measured in Excel: xlsx/print/k-pivots2).
            (layout.Rotation, layout.NameStep) = (-90, Math.Clamp((int)Math.Ceiling((LineHeight(style) + 1) / Math.Max(1, slot)), 1, Math.Max(1, layout.Slots)));
            return;
        }
        var wrapped = layout.Names.Select(name => name.Split('\n').SelectMany(line => WrapWords(line, style, slot)).ToList()).ToList();
        if (wrapped.Any(lines => lines.Any(line => Width(line, style) > slot)))
            return;
        layout.Labels = wrapped.Select(lines => string.Join("\n", lines)).ToList();
        layout.MaxLabelWidth = wrapped.Max(lines => lines.Max(line => Width(line, style)));
        layout.Rotation = 0;
    }

    /// <summary>
    /// Category labels of a horizontal axis turned a quarter by their own rotation wrap at half the outer plot area's
    /// height, in Word (measured with docx/local/tlb-*, tlc-*: a Calibri 9 label beside charts 150 to 550 pt high, 288
    /// and 432 pt wide, breaks where a line would pass half the chart's height less 10.1 to 12.7 pt, the plot area's 11
    /// pt margins; docx/external/libreoffice/extras-layout/xaxis-labelbreak).
    /// </summary>
    void WrapTurnedLabels(AxisLayout layout, double limit)
    {
        if (layout.Axis.IsValue || !layout.Axis.Horizontal || layout.Levels.Count > 0 || layout.Names.Count == 0 || limit <= 0
            || layout.Axis.TxPr?.Element(Ns.A + "bodyPr").Long("rot") is not (-5400000 or 5400000))
            return;
        var style = layout.Style;
        var wrapped = layout.Names.Select(name => name.Split('\n').SelectMany(line => WrapWords(line, style, limit)).ToList()).ToList();
        layout.Labels = wrapped.Select(lines => string.Join("\n", lines)).ToList();
        layout.MaxLabelWidth = wrapped.Max(lines => lines.Max(line => Width(line, style)));
    }

    /// <summary>
    /// Category labels beside a vertical axis wrap at half the outer plot area's width less the overhangs of the value
    /// labels centered on the plot's left and right edges, and keep only the lines that fit their category's height, the
    /// last one ending in an ellipsis (measured: bar charts 200 to 950 pt wide with 9 to 24 pt labels, value labels of
    /// several widths or none).
    /// </summary>
    void WrapVerticalLabels(AxisLayout layout, List<AxisLayout> axes, double outerWidth, double length)
    {
        var value = axes.FirstOrDefault(a => a.Axis.Id == layout.Axis.CrossAxisId && a.Axis.IsValue && a.Axis.Horizontal && a.HasLabels && a.Labels.Count > 0);
        var overhangs = value == null ? 0 : (Width(value.Labels[0], value.Style) + Width(value.Labels[^1], value.Style)) / 2;
        var limit = Math.Max(1, (outerWidth - overhangs) / 2);
        var style = layout.Style;
        var room = Math.Max(1, (int)LabelRows(style, length / Math.Max(1, layout.Slots)));
        const string ellipsis = "\u2026";
        layout.Cut.Clear();
        layout.Labels = layout.Names.Select((name, i) =>
        {
            var lines = WrapWords(name, style, limit);
            if (lines.Count <= room)
                return string.Join("\n", lines);
            layout.Cut.Add(i);
            // The last line that fits takes the words that fit with the ellipsis after them.
            var words = string.Join(" ", lines.Skip(room - 1)).Split(' ');
            var last = words[0];
            foreach (var word in words.Skip(1))
            {
                if (Width(last + " " + word + ellipsis, style) > limit)
                    break;
                last += " " + word;
            }
            return string.Join("\n", lines.Take(room - 1).Append(last + ellipsis));
        }).ToList();
        layout.MaxLabelWidth = layout.Labels.Count == 0 ? 0 : layout.Labels.Max(l => l.Split('\n').Max(line => Width(line, style)));
    }

    /// <summary>
    /// The factor on the default gap between a category axis and its labels (c:lblOffset, percent): half of the gap
    /// stays, the other half follows the percentage (measured: offsets of 0, 200, 400 and 1000 put 12 pt labels 0.5,
    /// 1.5, 2.5 and 5.5 default gaps below the axis).
    /// </summary>
    static double AxisLabelOffset(AxisLayout layout) =>
        layout.Axis.IsValue ? 1 : (1 + (ChartModel.Number(layout.Axis.Element, "lblOffset") ?? 100) / 100) / 2;

    /// <summary>
    /// Label rotation in degrees (negative rises to the right): the text body's own, else −45° when category labels
    /// do not fit. Dates have a rule of their own (<see cref="FitDates"/>).
    /// </summary>
    static double Rotation(AxisLayout layout, double length)
    {
        if (HandTurn(layout) is { } own)
            return own;
        if (layout.Axis.IsValue || !layout.Axis.Horizontal || layout.Categories == 0)
            return 0;
        // A label shown on every n-th category only (c:tickLblSkip) has n slots (measured with docx/local/csx-*: "2012-13f"
        // flat under 13 categories of 20.3 pt labelled every second one; LibreOffice's extras-layout/tdf138773 turned
        // where two slots are narrower).
        var skip = Math.Max(1, (int)(ChartModel.Number(layout.Axis.Element, "tickLblSkip") ?? 1));
        return layout.MaxLabelWidth > length * skip / layout.Slots ? -45 : 0;
    }

    /// <summary>The turn somebody gave the labels of an axis, in degrees, null where the chart finds it.</summary>
    static double? HandTurn(AxisLayout layout) => layout.Axis.TxPr?.Element(Ns.A + "bodyPr").Long("rot") is { } turn && turn != -60000000 ? turn / 60000.0 : null;

    /// <summary>The groups of the levels beyond the names of the categories, where the axis shows these in rows of their own; else none.</summary>
    List<List<(int Start, int End, string Name)>> LevelsOf(AxisLayout layout, ChartSeries? named) =>
        named is not { OuterCategories.Count: > 0 } || model.Says(layout.Axis.Element, "noMultiLvlLbl") ? []
        : named.OuterCategories.Select(level => CategoryGroups(level, layout.Categories)).ToList();

    /// <summary>The groups of an outer category level: from each named category to the next one (or the end).</summary>
    static List<(int Start, int End, string Name)> CategoryGroups(List<string?> level, int categories)
    {
        var starts = Enumerable.Range(0, Math.Min(level.Count, categories)).Where(i => level[i] != null).ToList();
        return starts.Select((start, k) => (start, k + 1 < starts.Count ? starts[k + 1] : categories, level[start]!)).ToList();
    }

    /// <summary>The labels' extent away from the axis.</summary>
    static double LabelExtent(AxisLayout layout)
    {
        var horizontal = layout.Axis.Horizontal;
        var high = LabelHeight(layout.Style, layout.Axis.IsValue ? 1 : layout.LabelLines);
        // Outer category levels add a row each, the label gap apart (measured: 7.5 pt between 12 pt rows).
        var levels = layout.Levels.Count * (LineHeight(layout.Style) + NameGap(layout.Style));
        if (layout.Rotation == 0)
            return horizontal ? high + levels : layout.MaxLabelWidth + VerticalLevels(layout);
        // Turned labels shown on every n-th category only take room for those shown (measured with docx/local/csr-*: a
        // long name of a skipped category of LibreOffice's extras-layout/tdf138773 leaves the plot area where it is,
        // one of a shown category raises its bottom 47.1 pt).
        var (sin, cos) = Turned(layout);
        // Upright numbers take as much room as if they were not turned, on every side (measured in Excel, PowerPoint and Word:
        // xlsx/print/c-steps).
        if (layout.Axis.IsValue && cos < 1e-9)
            return horizontal ? high : layout.MaxLabelWidth;
        var skip = horizontal && !layout.Axis.IsValue && layout.Dates == null && layout.NameStep == null ? Math.Max(1, (int)(ChartModel.Number(layout.Axis.Element, "tickLblSkip") ?? 1)) : 1;
        var widest = skip > 1 && layout.Labels.Count > 0
            ? layout.Labels.Where((_, i) => i % skip == 0).Max(l => l.Split('\n').Max(line => Width(line, layout.Style)))
            : layout.MaxLabelWidth;
        return horizontal
            ? widest * sin + high * cos + levels
            : layout.MaxLabelWidth * cos + high * sin;
    }

    /// <summary>The columns of the outer category levels beside a vertical axis on the left (see <see cref="LevelPad"/>), or 0.</summary>
    static double VerticalLevels(AxisLayout layout) =>
        layout.Levels.Count > 0 && layout.Side == "l" && layout.Rotation == 0 && !layout.Axis.Horizontal
            ? LevelPad + layout.Levels.Count * LevelColumn(layout.Style)
            : 0;

    static double LevelColumn(TextStyle style) => (LevelGap + 1) * LineHeight(style) + LevelPad;

    /// <summary>
    /// Office divides a vertical value axis by the plot area's outer box, the chart less its title, legend and 11 pt
    /// edges before the axis labels take their room, less this: into as many intervals as leave room for two labels
    /// more, each a single line of the labels' font high (measured with Word's docx/local/cvm-*: a column chart 60 to
    /// 280 pt high with value labels of 8 to 24 pt Calibri, 12 pt Arial and Times New Roman, 371 of 379 counts in steps
    /// of 2 pt, the rest charts of 8 pt labels under 80 pt, which Word lays out otherwise; cvq-*: a title or a legend
    /// at the bottom shortens the box by their room, category labels of 20 pt and a value axis title not; the outer box
    /// less 22.0 to 22.34 pt fits all; LibreOffice's extras-ooxmlexport/chart-in-footer: 0, 5, 10 in a chart 77 pt
    /// high; PowerPoint's corpus decks alike, local/catwrap-horizontal 95.6 → 96.5 %).
    /// </summary>
    const double ValueAxisSlack = 0.04;

    /// <summary>
    /// The side the labels of an axis stand on: "low" is where the axis they stand along begins, "high" where it ends, whatever
    /// its direction; next to an axis they are on its own side (measured in print: xlsx/print/c-axissides).
    /// </summary>
    static string LabelSide(AxisLayout layout, List<AxisLayout> axes)
    {
        if (layout.Axis.TickLabelPosition is not ("low" or "high"))
            return layout.Axis.Position;
        var far = layout.Axis.TickLabelPosition == "high" != (axes.Find(a => a.Axis.Id == layout.Axis.CrossAxisId)?.Axis.Reversed == true);
        return layout.Axis.Horizontal ? far ? "t" : "b" : far ? "r" : "l";
    }

    /// <summary>
    /// Labels "next to" an axis that does not cross at the edge of the plot area on their side are drawn beside it, inside,
    /// and take no room (measured in print, also of axes at the other edge: xlsx/print/c-axissides).
    /// </summary>
    bool LabelsInside(AxisLayout layout, List<AxisLayout> axes)
    {
        if (layout.Axis is not { TickLabelPosition: "nextTo", Crosses: not "max" } || axes.Find(a => a.Axis.Id == layout.Axis.CrossAxisId) is not { } cross)
            return false;
        if (!cross.Axis.IsValue)
            return cross.Lead > 1 || CrossedCategory(cross, layout.Axis) is > 0;
        if (layout.Axis.IsValue && !(Classic && layout.Groups.All(g => g.IsScatter)) || cross.Scale.Max <= cross.Scale.Min)
            return false;
        return CrossValue(cross, layout.Axis) > cross.Scale.Min;
    }

    /// <summary>The category a value axis is told to cross at, counted from 0, the one behind the last included; null where none is said.</summary>
    static int? CrossedCategory(AxisLayout category, ChartAxis value)
    {
        if (value.CrossesAt is not { } at)
            return null;
        var place = category.Groups.Select(g => g.DatePlace).FirstOrDefault(p => p != null) is { } dates ? dates(at) : Math.Round(at) - 1;
        return (int)Math.Clamp(place, 0, Math.Max(0, category.Between ? category.Categories : category.Categories - 1));
    }

    /// <summary>
    /// Where a value axis crosses those of the categories: at their beginning or end, or before the category it says, on it where
    /// the categories stand on the marks; behind the last one for one beyond them (measured in print: xlsx/print/c-axissides).
    /// </summary>
    static double CategoryCrossing(AxisLayout category, ChartAxis value) =>
        value.Crosses == "max" ? category.End
        : CrossedCategory(category, value) is { } place ? category.Between ? category.Boundary(place) : category.Center(place)
        : CrossingAt(category);

    /// <summary>The scales of the value axes by their ids, as the chart was drawn last.</summary>
    internal Dictionary<int, AxisScale> Scales { get; } = [];

    /// <summary>The axes of dates by their ids, with the steps they were drawn with last.</summary>
    internal Dictionary<int, DateAxis> Calendars { get; } = [];

    /// <summary>Finds the scales of all axes of values: one that follows another takes that one's.</summary>
    /// <param name="divided">The width and the height the axes divide into steps where those are not the plot area's own.</param>
    void ScaleValueAxes(List<AxisLayout> axes, Box plot, (double W, double H)? divided)
    {
        // The numbers beside a plot area tell how much room there is below it.
        foreach (var layout in axes.Where(a => a.Axis.IsValue && a.ScaledWith == null).OrderBy(a => near && a.Axis.Horizontal))
        {
            if (near)
                ScaleNear(layout, plot, axes);
            else
                ScaleValueAxis(layout, layout.Axis.Horizontal ? plot.W : plot.H, layout.Axis.Horizontal ? divided?.W : divided?.H);
        }
        foreach (var layout in axes.Where(a => a.ScaledWith != null))
            (layout.Scale, layout.Labels, layout.MaxLabelWidth) = (layout.ScaledWith!.Scale, layout.ScaledWith.Labels, layout.ScaledWith.MaxLabelWidth);
    }

    /// <param name="length">The axis's length in the plot area.</param>
    /// <param name="divided">
    /// The length the axis divides into intervals where that is not its own: a horizontal axis's plot area width before
    /// the labels beside it take their room; a vertical axis's outer plot area height (see <see cref="ValueAxisSlack"/>).
    /// </param>
    /// <param name="interval">The least length of an interval where it is not the axis's own rule.</param>
    void ScaleValueAxis(AxisLayout layout, double length, double? divided = null, double? interval = null)
    {
        double min = double.PositiveInfinity, max = double.NegativeInfinity;
        // A 100 % axis only where every group on it stacks to 100 %; mixed with others, the fractions are plotted as
        // values (measured: LibreOffice's stacked-non-stacked-mix-y-axis, a 100 % area at 1 beside columns up to 7).
        var percent = layout.Groups.Count > 0 && layout.Groups.All(g => g.PercentStacked);
        foreach (var group in layout.RangeGroups ?? layout.Groups)
        {
            foreach (var (lo, hi) in Classic ? WholeRanges(group, layout.Axis) : Ranges(group, layout.Axis))
            {
                min = Math.Min(min, lo);
                max = Math.Max(max, hi);
            }
        }
        if (double.IsInfinity(min)) (min, max) = (0, 1);

        var style = layout.Style;
        // At most ten intervals by the outer plot area (see Intervals); Office 2016 charts keep 1.1 lines beside an upright axis
        // and one label wide plus three font sizes below a level one.
        var extent = interval is { } least ? least
            : !layout.Axis.Horizontal ? LineStep(style) * 1.1
            : ex == null ? 7.5 * Width("0", style)
            : Math.Max(Width(Told(max, Format(layout)), style), Width(Told(min, Format(layout)), style)) + 3 * style.Size;
        int MaxIntervals(double largest) => interval == null && (layout.Axis.Horizontal ? ex == null : divided != null)
            ? Intervals(layout, divided ?? length, largest)
            : Math.Clamp((int)Math.Floor((divided ?? length) / Math.Max(1, extent)), 1, 10);
        // Histograms of Office 2016 charts end at the first major unit past their largest bin (measured: 24 on 0 … 25),
        // radar charts at the first one from their largest value (measured: 7.9 on 0 … 8, 9.6 on 0 … 10).
        var headroom = (ex?.Layout != "clusteredColumn" || Excel) && !layout.Groups.Any(g => g.IsRadar);
        // Powers stand a line of letters apart (measured: twelve on 138 pt are marked every second time).
        var powers = Math.Max(1, Math.Floor(length / (layout.Axis.Horizontal ? extent : LineStep(style))));
        // Bubbles have to fit: their axes reach beyond them by a share of the range of the values that grows with the scale of the bubbles.
        var bubbles = layout.Groups.Where(g => g.IsBubble).Select(g => AxisScaling.Bubbles(BubbleScale(g))).DefaultIfEmpty(0).Max();
        layout.Scale = AxisScaling.Compute(min, max, layout.Axis, MaxIntervals, percent, headroom, powers, points: layout.Groups.Count > 0 && layout.Groups.All(g => g.IsScatter), bubbles);
        Scales[layout.Axis.Id] = layout.Scale;
        TellNumbers(layout);
        // Between powers only the first and the last number and, of ten, the one below them have their room: 100000000 below 1E+10 is cut off (measured: xlsx/print/k-powers).
        if (Classic && layout.Scale.LogBase is > 1 and var power && layout.Labels.Count > 0)
            layout.MaxLabelWidth = Math.Max(Math.Max(Width(layout.Labels[0], style), Width(layout.Labels[^1], style)), power == 10 ? Width(AxisNumber(layout.Scale.Min / power / DisplayUnit(layout.Axis), Format(layout)), style) : 0);
    }

    /// <summary>
    /// A value axis's display unit label (c:dispUnitsLbl): its own text (c:tx) or the unit's name in the chart's
    /// language, in its text properties; null where the axis shows none.
    /// </summary>
    (string Text, TextStyle Style)? UnitLabel(ChartAxis axis)
    {
        if (!axis.IsValue || axis.Element.Element(Ns.C + "dispUnits")?.Element(Ns.C + "dispUnitsLbl") is not { } label)
            return null;
        var (rich, txPr) = (label.Element(Ns.C + "tx")?.Element(Ns.C + "rich"), label.Element(Ns.C + "txPr"));
        var own = string.Concat(rich?.Descendants(Ns.A + "t").Select(t => t.Value) ?? []);
        var words = own.Length > 0 ? own : DisplayUnitText(axis);
        if (words.Length == 0)
            return null;
        return (words, Style(txPr, "valueAxis", 10));
    }

    // A display unit label's line stands 3.6 pt beside the value labels, its end 2.5 pt below the top of the plot
    // area, in a column 9.5 pt wider than its line (measured: "Millionen" in 13.3 pt beside labels from 0 to 5).
    const double UnitLabelGap = 3.6, UnitLabelEnd = 2.5, UnitLabelColumn = 9.5;

    /// <summary>
    /// The display unit label of a value axis on the left or right: turned a quarter (reading upwards) beside the
    /// labels, its end at the top of the plot area (see <see cref="UnitLabelGap"/>).
    /// </summary>
    string ExUnitLabel(AxisLayout layout, double edge)
    {
        if (UnitLabel(layout.Axis) is not { } unit || layout.Side is not ("l" or "r"))
            return "";
        var (label, style) = unit;
        var w = Width(label, style);
        var away = NumberGap(layout.Style) + layout.MaxLabelWidth + UnitLabelGap + LineHeight(style) / 2;
        var x = layout.Side == "l" ? edge - away : edge + away;
        var top = layout.Scale.Ticks().Select(layout.Map).DefaultIfEmpty(0).Min() + UnitLabelEnd;
        return Turned(x, top + w, -90) + Written(label, style, 0, CenteredBaseline(style, 0)) + Upright();
    }

    static readonly Dictionary<string, double> DisplayUnits = new()
    {
        ["hundreds"] = 1e2, ["thousands"] = 1e3, ["tenThousands"] = 1e4, ["hundredThousands"] = 1e5, ["millions"] = 1e6,
        ["tenMillions"] = 1e7, ["hundredMillions"] = 1e8, ["billions"] = 1e9, ["trillions"] = 1e12,
    };

    /// <summary>The value an axis's labels are divided by (c:dispUnits: a built-in or custom unit), else 1.</summary>
    static double DisplayUnit(ChartAxis axis)
    {
        var units = axis.Element.Element(Ns.C + "dispUnits");
        if (units?.Element(Ns.C + "custUnit")?.Attribute("val")?.Value is { } custom
            && double.TryParse(custom, System.Globalization.NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && value > 0)
            return value;
        return units?.Element(Ns.C + "builtInUnit")?.Attribute("val")?.Value is { } name && DisplayUnits.TryGetValue(name, out var builtIn) ? builtIn : 1;
    }

    /// <summary>
    /// The default text of a display unit label in the chart's language (Office writes none: PowerPoint shows its own
    /// words, measured with a German Office: "Millionen", "x 10000").
    /// </summary>
    string DisplayUnitText(ChartAxis axis)
    {
        var units = axis.Element.Element(Ns.C + "dispUnits");
        var name = units?.Element(Ns.C + "builtInUnit")?.Attribute("val")?.Value;
        if (name == null)
            return units?.Element(Ns.C + "custUnit")?.Attribute("val")?.Value is { } custom ? "x " + custom : "";
        var german = culture.TwoLetterISOLanguageName == "de";
        return name switch
        {
            "hundreds" => german ? "Hunderte" : "Hundreds",
            "thousands" => german ? "Tausende" : "Thousands",
            "millions" => german ? "Millionen" : "Millions",
            "billions" => german ? "Milliarden" : "Billions",
            "trillions" => german ? "Billionen" : "Trillions",
            _ => "x " + DisplayUnits[name].ToString("0", CultureInfo.InvariantCulture),
        };
    }

    string Format(AxisLayout layout)
    {
        if (layout.Axis.OwnFormat == null && layout.Groups.Count > 0 && layout.Groups.All(g => g.PercentStacked))
            return "0%";
        // An axis without a format of its own takes that of the first value.
        return layout.Axis.OwnFormat ?? layout.Groups.Select(g => g.FormatAlong(layout.Axis)).FirstOrDefault(f => f != null) ?? layout.Axis.FormatCode;
    }

    /// <summary>The value ranges a group contributes to an axis (stacked groups contribute their sums).</summary>
    /// <param name="errors">Whether error bars count.</param>
    static IEnumerable<(double Min, double Max)> Ranges(ChartGroup group, ChartAxis axis, bool errors = true)
    {
        // Error bars count towards the range, those of stacked series too (measured: xlsx/print/c-errorbars).
        IEnumerable<(double, double)> Errors(ChartSeries s, bool alongX) =>
            errors && ErrorBars(group, s, alongX) is { } bars ? ErrorRanges(group, s, bars, alongX).OfType<(double Low, double Middle, double High)>().Select(r => (r.Low, r.High)) : [];
        if (group.IsScatter)
        {
            foreach (var s in group.Series)
            {
                var all = axis.Horizontal ? (s.XValues.Count > 0 ? s.XValues : Enumerable.Range(1, s.Values.Count).Select(i => (double?)i).ToList()) : s.Values;
                var values = all.Where(v => v.HasValue).Select(v => v!.Value).ToList();
                if (values.Count > 0) yield return (values.Min(), values.Max());
                foreach (var range in Errors(s, axis.Horizontal))
                    yield return range;
            }
            yield break;
        }
        if (!group.Stacked)
        {
            foreach (var s in group.Series)
            {
                var values = s.Values.Where(v => v.HasValue).Select(v => v!.Value).ToList();
                if (values.Count > 0) yield return (values.Min(), values.Max());
                foreach (var range in Errors(s, false))
                    yield return range;
            }
            yield break;
        }
        var count = group.Series.Count == 0 ? 0 : group.Series.Max(s => s.Values.Count);
        for (var i = 0; i < count; i++)
        {
            foreach (var end in ChartStacks.Ends(group.Series.Select(s => s.Values.ElementAtOrDefault(i)), group.PercentStacked, group.IsBar))
                yield return (end, end);
        }
        foreach (var range in group.Series.SelectMany(s => Errors(s, false)))
            yield return range;
    }

    /// <summary>The value at which the category axis crosses a value axis (and bars start).</summary>
    double CrossValue(AxisLayout value, ChartAxis? category)
    {
        var scale = value.Scale;
        var crosses = category?.Crosses ?? "autoZero";
        if (category?.CrossesAt is { } at)
            return Math.Clamp(at, scale.Min, scale.Max);
        return crosses switch
        {
            "min" => scale.Min,
            "max" => scale.Max,
            _ => Math.Clamp(scale.LogBase != null ? 1 : 0, scale.Min, scale.Max),
        };
    }

    /// <summary>
    /// The gridlines of an axis. There is none where the line of another axis stands, and no minor one where a major one is
    /// (measured in print: xlsx/print/c-axissides; Word draws none under its axes either).
    /// </summary>
    string Gridlines(AxisLayout layout, List<AxisLayout> axes, Box plot)
    {
        var svg = new StringBuilder();
        var covered = axes.Where(a => a.Visible && a.Axis.CrossAxisId == layout.Axis.Id && AxisOutline(a.Axis) is { Visible: true })
            .Select(a => layout.Axis.IsValue ? layout.Map(CrossValue(layout, a.Axis)) : CategoryCrossing(layout, a.Axis)).ToList();
        foreach (var (element, minor) in new[] { (layout.Axis.MinorGridlines, true), (layout.Axis.MajorGridlines, false) })
        {
            if (element == null)
                continue;
            var outline = GridOutline(element);
            IEnumerable<double> positions;
            IEnumerable<double> taken = covered;
            if (layout.Axis.IsValue)
            {
                positions = (minor ? layout.Scale.MinorTicks() : layout.Scale.Ticks()).Select(layout.Map);
                if (minor && layout.Axis.MajorGridlines != null)
                    taken = [.. covered, .. layout.Scale.Ticks().Select(layout.Map)];
            }
            else
                positions = CategoryMarks(layout, minor, lines: true).Select(layout.Mark);
            positions = positions.Where(p => !taken.Any(t => Math.Abs(t - p) < 0.01));
            if (slide.Presentation.Excel && outline is { Visible: true, Fill: GradientFill } && positions.ToList() is { Count: > 0 } lines)
            {
                // On sheets a gradient runs over all of them together (measured: c-chartstyles 205, c-chartstyles-newer 408).
                var (first, last) = (lines.Min(), lines.Max());
                var over = layout.Axis.Horizontal ? new Box(first, plot.Y, last - first, plot.H) : new Box(plot.X, first, plot.W, last - first);
                var path = string.Concat(lines.Select(p => layout.Axis.Horizontal ? $"M{Px(p)} {Px(plot.Y)}V{Px(plot.Bottom)}" : $"M{Px(plot.X)} {Px(p)}H{Px(plot.Right)}"));
                svg.Append(Mark(Lines(minor), Effected(element.Element(Ns.C + "spPr"), $"<path d=\"{path}\" fill=\"none\"{paint.Stroke(outline, over.W * PxPerPt, over.H * PxPerPt, defs, offset: (over.X * PxPerPt, over.Y * PxPerPt))}/>", over), layout.Axis.Id));
                continue;
            }
            svg.Append(Mark(Lines(minor), Effected(element.Element(Ns.C + "spPr"), string.Concat(positions.Select(p => layout.Axis.Horizontal
                ? GridLine(outline, p, plot.Y, p, plot.Bottom)
                : GridLine(outline, plot.X, p, plot.Right, p))), plot), layout.Axis.Id));
        }
        return svg.ToString();
    }

    /// <summary>
    /// The line of c:majorGridlines or c:minorGridlines: its own, else 0.75 pt light gray (charts without style part:
    /// the Office 2007 style's, under their own).
    /// </summary>
    Outline GridOutline(XElement gridlines) =>
        LineOver(gridlines.Element(Ns.C + "spPr")?.Element(Ns.A + "ln"), new Outline(9525, new SolidFill(RgbColor.FromHex("D9D9D9")), "solid", "flat", "round", 8, "sng"),
            minor: gridlines.Name.LocalName == "minorGridlines");

    /// <summary>The line of an axis: its own, else 0.75 pt gray (charts without style part: as gridlines).</summary>
    Outline AxisOutline(ChartAxis axis) =>
        LineOver(axis.SpPr?.Element(Ns.A + "ln"), new Outline(9525, new SolidFill(RgbColor.FromHex("BFBFBF")), "solid", "flat", "round", 8, "sng"));

    /// <summary>An axis or grid line: its own a:ln (in charts without style part over the style's line), else the default.</summary>
    Outline LineOver(XElement? own, Outline automatic, bool minor = false)
    {
        if (legacy != null)
            return OutlineReader.Merge(own != null ? [LegacyAxisLine(minor), (own, colors)] : [LegacyAxisLine(minor)])!;
        return own != null ? OutlineReader.Merge([(own, colors)])! : automatic;
    }

    string AxisLine(AxisLayout layout, List<AxisLayout> axes, Box plot)
    {
        var outline = AxisOutline(layout.Axis);
        if (outline is not { Visible: true } && !Marked)
            return "";
        // The axis line lies where it crosses the perpendicular axis.
        var cross = axes.FirstOrDefault(a => a.Axis.Id == layout.Axis.CrossAxisId);
        double position;
        if (cross is { Axis.IsValue: true })
            position = cross.Map(CrossValue(cross, layout.Axis));
        else if (cross != null)
            position = CategoryCrossing(cross, layout.Axis);
        else
            position = layout.Axis.Horizontal ? plot.Bottom : plot.X;
        var outward = layout.Axis.Position is "b" or "r" ? 1 : -1;
        // It moves beyond the labels of another axis on its side with its own labels, where it stands at the edge of the plot area.
        if (layout.Side == layout.Axis.Position && Math.Abs(position - layout.Side switch { "l" => plot.X, "r" => plot.Right, "t" => plot.Y, _ => plot.Bottom }) < 0.01)
            position += outward * layout.Beyond;
        var line = Marked ? layout.Axis.Horizontal ? ZoneLine((plot.X, position), (plot.Right, position)) : ZoneLine((position, plot.Y), (position, plot.Bottom)) : "";
        if (outline is not { Visible: true })
            return Mark(ChartPartKind.Axis, line, layout.Axis.Id);
        var svg = new StringBuilder(layout.Axis.Horizontal
            ? GridLine(outline, plot.X, position, plot.Right, position)
            : GridLine(outline, position, plot.Y, position, plot.Bottom));

        // Tick marks: out, in or cross.
        foreach (var (mark, minor) in new[] { (layout.Axis.MajorTickMark, false), (layout.Axis.MinorTickMark, true) })
        {
            if (mark is not ("out" or "in" or "cross"))
                continue;
            var length = Tick(layout.Style, minor);
            var (from, to) = mark switch { "out" => (0.0, length), "in" => (-length, 0.0), _ => (-length, length) };
            foreach (var t in Marks(layout, minor))
            {
                svg.Append(layout.Axis.Horizontal
                    ? GridLine(outline, t, position + outward * from, t, position + outward * to)
                    : GridLine(outline, position + outward * from, t, position + outward * to, t));
            }
        }
        return Mark(ChartPartKind.Axis, line + Effected(layout.Axis.SpPr, svg.ToString(), layout.Axis.Horizontal ? plot with { Y = position, H = 0 } : plot with { X = position, W = 0 }), layout.Axis.Id);
    }

    /// <summary>
    /// How long the tick marks of an axis are, by the size of its letters, whatever their font; those that cross it are so on both
    /// sides (measured in Excel and PowerPoint with letters of 8 to 24 pt: xlsx/print/c-tickmarks).
    /// </summary>
    double Tick(TextStyle style, bool minor = false) => ex != null ? TickLength * (minor ? 0.5 : 1) : near ? minor ? NearMinorTick : NearTick : (minor ? 0.2385 : 0.3175) * style.Size;

    /// <summary>Where the tick marks of an axis stand.</summary>
    static IEnumerable<double> Marks(AxisLayout layout, bool minor) => layout.Axis.IsValue
        ? (minor ? layout.Scale.MinorTicks() : layout.Scale.Ticks()).Select(layout.Map)
        : CategoryMarks(layout, minor, lines: false).Select(layout.Mark);

    /// <summary>
    /// Where the marks and gridlines of a category axis stand, in categories from the first on: at each, or at every so many of them
    /// (c:tickMarkSkip). A minor mark stands half that many after each, but where that is beyond the end of the axis with the other
    /// one. Minor lines stand there, too, none with a major one, and with both none at a boundary between two categories. On an axis
    /// of dates all of them stand by the calendar (measured in Excel and PowerPoint: xlsx/print/c-tickmarks, c-dates).
    /// </summary>
    static IEnumerable<double> CategoryMarks(AxisLayout layout, bool minor, bool lines)
    {
        var last = layout.Between ? layout.Categories : layout.Categories - 1;
        if (layout.Dates is { } dates)
            return dates.Places(minor ? dates.Minor : dates.Major, last).Select(place => (double)place);
        var skip = Math.Max(1, (int)(ChartModel.Number(layout.Axis.Element, "tickMarkSkip") ?? 1));
        var every = Enumerable.Range(-layout.Lead, last + layout.Lead + 1).Where(i => i % skip == 0).Select(i => (double)i);
        if (!minor)
            return every;
        var half = skip / 2.0;
        if (!lines)
            return every.Select(place => place + half <= last ? place + half : place);
        var alone = layout.Axis.MajorGridlines == null;
        return every.SelectMany(place => new[] { place, place + half }).Where(place => place <= last && (alone || place != Math.Floor(place)));
    }

    string AxisLabels(AxisLayout layout, List<AxisLayout> axes, Box plot)
    {
        var svg = new StringBuilder();
        var style = layout.Style;
        var step = Step(style);
        var positions = layout.Axis.IsValue
            ? layout.Scale.Ticks().Select(layout.Map).ToList()
            : Enumerable.Range(0, layout.Categories).Select(layout.Center).ToList();

        var (left, right, top, bottom) = LabelEdges(layout, axes, plot);
        var angle = Math.Abs(layout.Rotation) * Math.PI / 180;
        // A category axis may label only every n-th category (c:tickLblSkip).
        var skip = layout.Axis.IsValue || layout.Dates != null ? 1 : layout.NameStep ?? Math.Max(1, (int)(ChartModel.Number(layout.Axis.Element, "tickLblSkip") ?? 1));
        var gap = LabelGap(layout);
        for (var i = 0; i < layout.Labels.Count && i < positions.Count; i++)
        {
            // Of dates those that are not shown have no label.
            if (i % skip != 0 || layout.Dates != null && layout.Labels[i].Length == 0)
                continue;
            var label = layout.Labels[i];
            var labelStyle = layout.LabelColors.ElementAtOrDefault(i) is { } color ? style with { Color = color } : style;
            var w = LabelWidth(layout, i);
            var p = positions[i];
            if (layout.Rotation != 0 && layout.Side is not "b")
            {
                svg.Append(TurnedName(layout, i, labelStyle, p, layout.Side switch { "l" => left, "r" => right, _ => top }, gap));
                continue;
            }
            if (layout.Rotation != 0 && layout.Side is "b")
            {
                // Rotated labels: the end (rising) or start (falling) of the text's middle line at the category,
                // with the rotated box keeping the usual gap below the axis.
                var anchorY = bottom + (near ? gap : NameGap(style)) + (Up(style) + Down(style)) / 2 * Math.Cos(angle);
                Reach(p, anchorY, layout.Rotation < 0 ? -w : 0, layout.Rotation < 0 ? 0 : w, label.Split('\n').Length * step, layout.Rotation);
                svg.Append(Turned(p, anchorY, layout.Rotation));
                if (label.Contains('\n'))
                {
                    // Wrapped labels (WrapTurnedLabels): the lines centered on each other, the longest one ending at
                    // the anchor, the block's middle at the category (measured: Word's docx/local/tlb-183, three lines
                    // 11 pt apart, their middles within 0.1 pt).
                    var lines = label.Split('\n');
                    var block = w;
                    for (var k = 0; k < lines.Length; k++)
                    {
                        var lineWidth = Width(Classic && k == lines.Length - 1 && layout.Cut.Contains(i) ? lines[k][..^1] : lines[k], style);
                        var x = layout.Rotation < 0 ? -block + (block - lineWidth) / 2 : (block - lineWidth) / 2;
                        svg.Append(Written(lines[k], labelStyle, x, Middle(style, 0) + (k - (lines.Length - 1) / 2.0) * step));
                    }
                }
                else
                    svg.Append(Written(label, labelStyle, layout.Rotation < 0 ? -w : 0, Middle(style, 0)));
                svg.Append(Upright());
                continue;
            }
            if (layout.Side is "l" or "r")
                Reach(layout.Side == "l" ? left - gap - w : right + gap, p, 0, w, label.Split('\n').Length * step);
            else
                Reach(p, layout.Side == "b" ? bottom + gap + label.Split('\n').Length * step / 2 : top - gap - label.Split('\n').Length * step / 2, -w / 2, w / 2, label.Split('\n').Length * step);
            switch (layout.Side)
            {
                case "l" or "r" when label.Contains('\n'):
                {
                    // Wrapped labels: a block as wide as its longest line beside the axis, the lines centered in it
                    // and the block centered on the category; a label cut short centers its last line without the
                    // ellipsis (measured).
                    var lines = label.Split('\n');
                    var block = w;
                    var blockLeft = layout.Side == "l" ? left - gap - block : right + gap;
                    var baseline = Beside(style, p) - (lines.Length - 1) * step / 2;
                    for (var k = 0; k < lines.Length; k++)
                    {
                        var centered = k == lines.Length - 1 && layout.Cut.Contains(i) ? lines[k][..^1] : lines[k];
                        svg.Append(Written(lines[k], labelStyle, blockLeft + (block - Width(centered, style)) / 2, baseline));
                        baseline += step;
                    }
                    break;
                }
                case "l":
                    svg.Append(Written(label, labelStyle, left - gap - w, Beside(style, p)));
                    break;
                case "r":
                    svg.Append(Written(label, labelStyle, right + gap, Beside(style, p)));
                    break;
                case "b":
                case "t":
                {
                    // Lines centered, or flush with the category's slot edge (c:lblAlgn l, r; measured).
                    var lines = label.Split('\n');
                    var (slot0, slot1) = Slot(layout, i);
                    var baseline = layout.Side == "b"
                        ? bottom + gap + Up(style)
                        : top - gap - (near ? 0 : 2 * LabelRise(style)) - Down(style) - (lines.Length - 1) * step;
                    foreach (var line in lines)
                    {
                        var lw = Width(line, style);
                        var x = layout.Axis.IsValue ? p - lw / 2 : layout.Align switch
                        {
                            "l" => slot0,
                            "r" => slot1 - lw,
                            _ => p - lw / 2,
                        };
                        svg.Append(Written(line, labelStyle, x, baseline));
                        baseline += step;
                    }
                    break;
                }
            }
        }
        if (layout.Levels.Count > 0 && layout.Side is "b" or "t" && (layout.Rotation == 0 || layout.NameStep != null))
            svg.Append(CategoryLevels(layout, layout.Side == "b" ? bottom : top, gap));
        if (VerticalLevels(layout) > 0 && !layout.Inside)
            svg.Append(VerticalCategoryLevels(layout, left));
        return svg.ToString();
    }

    /// <summary>
    /// The outer levels of multi-level categories beside a vertical axis on the left: a column per level beyond the
    /// categories' own labels (see <see cref="LevelPad"/>), each name turned to read upwards, its descent towards the
    /// axis, centered on its group, and lines along the group edges from the axis through the level's column
    /// (measured with Word's docx/local/mlv-*; LibreOffice's extras-layout/tdf126244: 2011 and 2012 under FIRST LEVEL).
    /// </summary>
    string VerticalCategoryLevels(AxisLayout layout, double axis)
    {
        var svg = new StringBuilder();
        var style = layout.Style;
        var lineHeight = LineHeight(style);
        var outline = AxisOutline(layout.Axis);
        var edge = axis - LabelGap(layout) - layout.MaxLabelWidth - LevelPad;
        foreach (var level in layout.Levels)
        {
            var baseline = edge - LevelGap * lineHeight - Descent(style);
            edge -= LevelColumn(style);
            foreach (var (start, end, name) in level)
            {
                var middle = (layout.Boundary(start) + layout.Boundary(end)) / 2;
                svg.Append(Turned(baseline, middle, -90));
                svg.Append(Written(name, style, -Width(name, style) / 2, 0));
                svg.Append(Upright());
            }
            if (outline is { Visible: true })
            {
                foreach (var boundary in level.Select(g => g.Start).Append(layout.Categories).Distinct())
                {
                    var y = layout.Boundary(boundary);
                    svg.Append(GridLine(outline, axis, y, edge, y));
                }
            }
        }
        return svg.ToString();
    }

    /// <summary>A category's slot along the axis: between its boundaries, or around its point on midCat axes.</summary>
    static (double From, double To) Slot(AxisLayout layout, int i)
    {
        double a, b;
        if (layout.Between)
            (a, b) = (layout.Boundary(i), layout.Boundary(i + 1));
        else
        {
            var half = Math.Abs(layout.End - layout.Start) / Math.Max(1, layout.Slots - 1) / 2;
            (a, b) = (layout.Center(i) - half, layout.Center(i) + half);
        }
        return (Math.Min(a, b), Math.Max(a, b));
    }

    /// <summary>
    /// The outer levels of multi-level categories: a row per level after the categories' own labels, the label gap
    /// apart, each name centered over its group, and lines along the group edges from the axis through the level's
    /// row (measured: 2023 and 2024 under Q1 to Q4 with lines at both ends and between them).
    /// </summary>
    string CategoryLevels(AxisLayout layout, double axis, double first)
    {
        var svg = new StringBuilder();
        var style = layout.Style;
        var lineHeight = LineHeight(style);
        var gap = NameGap(style);
        var down = layout.Side == "b" ? 1 : -1;
        var outline = AxisOutline(layout.Axis);
        // From the axis to the end of the categories' row.
        var edge = first + (layout.Rotation == 0 ? LabelHeight(style, layout.LabelLines) : layout.MaxLabelWidth);
        foreach (var level in layout.Levels)
        {
            edge += gap;
            var baseline = down > 0 ? axis + edge + Ascent(style) : axis - edge - 2 * LabelRise(style) - Descent(style);
            foreach (var (start, end, name) in level)
            {
                var (a, b) = (layout.Boundary(start), layout.Boundary(end));
                svg.Append(Written(name, style, (a + b) / 2 - Width(name, style) / 2, baseline));
            }
            edge += lineHeight;
            if (outline is { Visible: true })
            {
                foreach (var boundary in level.Select(g => g.Start).Append(layout.Categories).Distinct())
                {
                    var x = layout.Boundary(boundary);
                    svg.Append(GridLine(outline, x, axis, x, axis + down * edge));
                }
            }
        }
        return svg.ToString();
    }

    // ---------------------------------------------------------------- series

    /// <summary>Where the bar of a group's series at <paramref name="place"/> begins in its category, and how wide it is.</summary>
    static (double Offset, double Width) BarPlace(ChartGroup group, int place, AxisLayout category)
    {
        var (offset, share) = BarShare(group, place);
        var whole = Math.Abs(category.End - category.Start) / category.Slots;
        return (offset * whole, share * whole);
    }

    /// <summary>The same in parts of the category.</summary>
    static (double Offset, double Width) BarShare(ChartGroup group, int place)
    {
        var gap = group.GapWidth / 100;
        var overlap = group.Stacked ? 1 : Math.Clamp(group.Overlap / 100, -1, 1);
        var slots = group.Stacked ? 1 : group.Series.Count;
        var width = 1 / (slots - (slots - 1) * overlap + gap);
        return (gap * width / 2 + place * width * (1 - overlap), width);
    }

    string Bars(ChartGroup group, AxisLayout category, AxisLayout value)
    {
        var svg = new StringBuilder();
        var n = group.Series.Count;
        if (n == 0 || category.Categories == 0)
            return "";
        var direction = Math.Sign(category.End - category.Start);
        var cross = CrossValue(value, category.Axis);

        // What the bars of each category reach so far, above and below zero.
        var (positive, negative) = (new double[category.Categories], new double[category.Categories]);
        for (var k = 0; k < n; k++)
            svg.Append(Together(() => BarsOf(group.Series[k], k)));

        string BarsOf(ChartSeries series, int k)
        {
            var svg = new StringBuilder();
            for (var i = 0; i < category.Categories; i++)
            {
                if (series.Values.ElementAtOrDefault(i) is not { } v)
                    continue;
                var total = group.PercentStacked ? group.Series.Sum(s => Math.Abs(s.Values.ElementAtOrDefault(i) ?? 0)) : 1;
                double from, to;
                if (group.Stacked)
                {
                    if (group.PercentStacked) v = total == 0 ? 0 : v / total;
                    if (v >= 0) { from = positive[i]; positive[i] += v; to = positive[i]; }
                    else { from = negative[i]; negative[i] += v; to = negative[i]; }
                }
                else
                {
                    from = cross;
                    to = v;
                }
                var (offset, barWidth) = BarPlace(group, group.Stacked ? 0 : k, category);
                var c0 = category.Boundary(i) + direction * offset;
                var c1 = c0 + direction * barWidth;
                var (v0, v1) = (value.Map(from), value.Map(to));
                var box = group.Horizontal
                    ? new Box(Math.Min(v0, v1), Math.Min(c0, c1), Math.Abs(v1 - v0), Math.Abs(c1 - c0))
                    : new Box(Math.Min(c0, c1), Math.Min(v0, v1), Math.Abs(c1 - c0), Math.Abs(v1 - v0));
                var bar = svg.Length;
                var (barFill, barOutline) = (PointFill(group, series, i), PointOutline(series, i));
                if (v < 0 && Inverted(series, i) is { } inverted)
                    (barFill, barOutline) = inverted;
                if (barFill is PictureFill picture && PictureOptions(series, i) is { Format: "stack" or "stackScale" } options)
                {
                    // Stacked pictures repeat from the bar's base: as wide as the bar at their own proportions, or one
                    // per c:pictureStackUnit of the value axis (catalog: chart.formatting).
                    var across = group.Horizontal ? box.H : box.W;
                    var tile = options.Format == "stackScale"
                        ? Math.Abs(value.Map(options.Unit) - value.Map(0))
                        : picture.NaturalSize.W > 0 ? across * picture.NaturalSize.H / picture.NaturalSize.W : across;
                    if (group.Horizontal && picture.NaturalSize.H > 0 && options.Format == "stack")
                        tile = across * picture.NaturalSize.W / picture.NaturalSize.H;
                    svg.Append(ShapePart(series, i, box, StackedPicture(box, picture, barOutline, group.Horizontal, v0, Math.Max(0.5, tile))));
                }
                else if (Excel)
                    svg.Append(ShapePart(series, i, box, barFill, barOutline, (f, o) => ExcelShaded(f, o, AutoPointColor(group, series, i), (f, o) => ExcelColumn(box, f, o))));
                else if (slide.Presentation.Exact)
                    svg.Append(ShapePart(series, i, box, barFill, barOutline, (f, o) => Rect(OnWordGrid(box, group.Horizontal, v0, !group.Stacked || from == 0), f, o, snap: false)));
                else
                    svg.Append(ShapePart(series, i, box, barFill, barOutline, (f, o) => Bar(box, f, o)));
                svg.Append(BodySpot(series, i, box));

                // What of a bar lies beyond the ends of the axis is cut off, not its shape changed (measured: xlsx/print/c-beyond). In Excel the label stands by the
                // whole bar, too, but stays in the chart (c-barlabels).
                if (!slide.Presentation.Excel)
                    (v0, v1) = (value.Held(v0), value.Held(v1));
                if (!value.Holds(from) || !value.Holds(to))
                    CutFrom(svg, bar, Spanned(category, value));

                if (DataLabel(group, series, i) is { } spec && series.Values[i] is { } raw && !Beyond(value, to))
                {
                    var label = LabelText(spec, series, i, raw, total);
                    var (w, h) = LabelSize(spec, label);
                    var position = spec.Position ?? (group.Stacked ? "ctr" : "outEnd");
                    var across = (c0 + c1) / 2;
                    var grows = Math.Sign(v1 - v0) is var sign && sign != 0 ? sign : group.Horizontal ? 1 : -1;
                    // Of bars that lie one after the other across the page the inner end is the right one and their foot the left one, of those below zero, too.
                    if (slide.Presentation.Excel && group is { Stacked: true, Horizontal: true } && grows < 0 && position is ("inEnd" or "inBase"))
                        position = position == "inEnd" ? "inBase" : "inEnd";
                    var extent = group.Horizontal ? w : h;
                    // Start of the label box along the value direction (smaller coordinate).
                    var along = position switch
                    {
                        "ctr" => (v0 + v1) / 2 - extent / 2,
                        "inEnd" => grows > 0 ? v1 - LabelOffset - extent : v1 + LabelOffset,
                        "inBase" => grows > 0 ? v0 + LabelOffset : v0 - LabelOffset - extent,
                        _ => grows > 0 ? v1 + LabelOffset : v1 - LabelOffset - extent,
                    };
                    // In bars beside each other it does not reach beyond the foot of its own, however low that is (xlsx/print/c-barlabels; stacked ones let it).
                    if (slide.Presentation.Excel && !group.Stacked && position is ("ctr" or "inEnd"))
                        along = grows > 0 ? Math.Max(along, v0 + LabelOffset) : Math.Min(along, v0 - LabelOffset - extent);
                    var own = group.Horizontal ? new Box(along, across - h / 2, w, h) : new Box(across - w / 2, along, w, h);
                    var placed = Moved(spec, slide.Presentation.Excel ? InChart(own) : own);
                    var start = dataLabels.Length;
                    var (corners, middles) = Frame(box);
                    LeaderTo(spec, placed, middles, corners);
                    var (half, low, high) = ((v0 + v1) / 2, Math.Min(c0, c1), Math.Max(c0, c1));
                    DrawLabel(spec, label, placed.X, placed.Y, start, group.Horizontal
                        ? BarTip(group.Stacked, placed, (v0, across), (v1, across), ((half, low), (half, high)))
                        : BarTip(group.Stacked, placed, (across, v0), (across, v1), ((low, half), (high, half))));
                }
            }
            return svg.ToString();
        }
        if (Classic && group.Stacked && group.Element.Element(Ns.C + "serLines") is { } lines)
            svg.Append(SeriesLines(group, lines, category, value));
        return svg.ToString();
    }

    List<(double X, double Y)?> SeriesPoints(ChartGroup group, int k, AxisLayout category, AxisLayout value, double[] stack)
    {
        var series = group.Series[k];
        var points = new List<(double X, double Y)?>();
        for (var i = 0; i < category.Categories; i++)
        {
            var v = series.Values.ElementAtOrDefault(i);
            if (i >= category.Categories - category.Ahead)
            {
                points.Add(null);
                continue;
            }
            if (v == null && BlanksAs == "zero" && !series.Fillers.Contains(i))
                v = 0;
            if (group.Stacked)
            {
                var total = group.PercentStacked ? group.Series.Sum(s => Math.Abs(s.Values.ElementAtOrDefault(i) ?? 0)) : 1;
                stack[i] += (v ?? 0) / (total == 0 ? 1 : total);
                v = stack[i];
            }
            if (v is not { } value1)
            {
                points.Add(null);
                continue;
            }
            var c = category.Center(i);
            var p = value.Map(value1);
            points.Add(category.Axis.Horizontal ? (c, p) : (p, c));
        }
        return points;
    }

    string Lines(ChartGroup group, AxisLayout category, AxisLayout value)
    {
        var svg = new StringBuilder();
        var stack = new double[category.Categories];
        var all = Enumerable.Range(0, group.Series.Count).Select(k => SeriesPoints(group, k, category, value, new double[category.Categories])).ToList();
        var under = !Classic || group.Type == "stockChart";
        var plot = Spanned(category, value);
        if (under)
            svg.Append(StockElements(group, category, value, all));
        for (var k = 0; k < group.Series.Count; k++)
        {
            var series = group.Series[k];
            var points = SeriesPoints(group, k, category, value, stack);
            var outline = SeriesOutline(group, series);
            var smooth = model.Says(series.Element, "smooth");
            if (outline is { Visible: true })
                svg.Append(SeriesLine(series, points, outline, smooth, plot));
            svg.Append(MarkersOf(group, series, points, outline, p => Lies(p, plot), i => Classic ? -1 : i)).Append(Spots(series, points));
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i] is { } p && series.Values.ElementAtOrDefault(i) is { } raw && !Beyond(value, group.Stacked ? stack[i] : raw) && DataLabel(group, series, i) is { } spec)
                    LabelAtPoint(spec, LabelText(spec, series, i, raw, 0), Held(p, plot).X, Held(p, plot).Y, spec.Position ?? "r", BesidePoint(group, series, i, outline));
            }
        }
        if (!under)
            svg.Append(StockElements(group, category, value, all));
        return svg.ToString();
    }

    /// <summary>The markers of a series at the points that <paramref name="shown"/> allows.</summary>
    /// <param name="filled">The point whose fill a marker takes, −1 for that of the series, where the colors do not vary.</param>
    string MarkersOf(ChartGroup group, ChartSeries series, List<(double X, double Y)?> points, Outline? outline, Func<(double X, double Y), bool> shown, Func<int, int> filled) => Together(() =>
    {
        var svg = new StringBuilder();
        var usual = Marker(group, series);
        for (var i = 0; i < points.Count; i++)
        {
            if (points[i] is not { } p || !shown(p) || PointMarker(series, i, usual) is not { } marker)
                continue;
            svg.Append(ShapePart(series, i, MarkerRoom(marker, p, outline), Varied(group)
                ? DrawMarker(marker, i, p.X, p.Y, PointFill(group, series, i), outline, edge: AutoPointColor(group, series, i))
                : DrawMarker(marker, series.Index, p.X, p.Y, PointFill(group, series, filled(i)), outline), marker: true));
        }
        return svg.ToString();
    }, markers: true);

    /// <summary>
    /// Drop lines (each category's highest point down to the axis), high-low lines (its lowest to its highest
    /// point) and up/down bars (first series to last, as wide as a category divided by 1 + gap width) of line and
    /// stock charts (catalog: chart.line, chart.stock); the bars cover the lines and the series are drawn on top.
    /// </summary>
    string StockElements(ChartGroup group, AxisLayout category, AxisLayout value, List<List<(double X, double Y)?>> points)
    {
        var (drops, spans, ups, downs) = (new StringBuilder(), new StringBuilder(), new StringBuilder(), new StringBuilder());
        var horizontal = category.Axis.Horizontal;
        double Along((double X, double Y) p) => value.Held(horizontal ? p.Y : p.X);
        string Segment(Outline outline, double c, double v0, double v1) => horizontal
            ? Polyline([(c, v0), (c, v1)], outline, closed: false)
            : Polyline([(v0, c), (v1, c)], outline, closed: false);
        Outline LineOf(XElement element) => element.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } ln
            ? OutlineReader.Merge([(ln, colors)])!
            : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");

        for (var i = 0; i < category.Categories; i++)
        {
            var present = points.Select(p => p.ElementAtOrDefault(i)).Where(p => p.HasValue).Select(p => Along(p!.Value)).ToList();
            if (present.Count == 0)
                continue;
            var c = category.Center(i);
            // Screen coordinates grow downwards: the highest value has the smallest y (largest x for bars).
            var (low, high) = horizontal ? (present.Max(), present.Min()) : (present.Min(), present.Max());
            if (group.Element.Element(Ns.C + "dropLines") is { } dropLines)
                drops.Append(Segment(LineOf(dropLines), c, value.Map(CrossValue(value, category.Axis)), high));
            if (group.Element.Element(Ns.C + "hiLowLines") is { } hiLowLines && present.Count > 1)
                spans.Append(Segment(LineOf(hiLowLines), c, low, high));
        }

        if (group.Element.Element(Ns.C + "upDownBars") is { } bars && points.Count > 1)
        {
            var gap = (ChartModel.Number(bars, "gapWidth") ?? 150) / 100;
            var width = Math.Abs(category.End - category.Start) / Math.Max(1, category.Slots) / (1 + gap);
            for (var i = 0; i < category.Categories; i++)
            {
                if (group.Series[0].Values.ElementAtOrDefault(i) is not { } open || group.Series[^1].Values.ElementAtOrDefault(i) is not { } close
                    || points[0].ElementAtOrDefault(i) is not { } from || points[^1].ElementAtOrDefault(i) is not { } to)
                    continue;
                var part = bars.Element(Ns.C + (close >= open ? "upBars" : "downBars"));
                var spPr = part?.Element(Ns.C + "spPr");
                var fill = FillReader.FindFill(spPr) is { } f ? ReadFill(f) : new SolidFill(close >= open ? RgbColor.White : RgbColor.Black);
                var outline = spPr?.Element(Ns.A + "ln") is { } ln ? OutlineReader.Merge([(ln, colors)])
                    : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");
                var c = category.Center(i);
                var (v0, v1) = (Math.Min(Along(from), Along(to)), Math.Max(Along(from), Along(to)));
                var box = horizontal ? new Box(c - width / 2, v0, width, v1 - v0) : new Box(v0, c - width / 2, v1 - v0, width);
                (close >= open ? ups : downs).Append(Bar(box, fill, outline));
            }
        }
        var plot = Spanned(category, value);
        string Drawn(string name, StringBuilder what, ChartPartKind kind) =>
            Mark(kind, Effected(group.Element.Descendants(Ns.C + name).FirstOrDefault()?.Element(Ns.C + "spPr"), what.ToString(), plot), PlaceOf(group));
        return Drawn("dropLines", drops, ChartPartKind.DropLines) + Drawn("hiLowLines", spans, ChartPartKind.HighLowLines) + Drawn("upBars", ups, ChartPartKind.UpBars) + Drawn("downBars", downs, ChartPartKind.DownBars);
    }

    string Areas(ChartGroup group, AxisLayout category, AxisLayout value)
    {
        var svg = new StringBuilder();
        var stack = new double[category.Categories];
        var baseline = Enumerable.Repeat(value.Map(CrossValue(value, category.Axis)), category.Categories).ToArray();
        var horizontal = category.Axis.Horizontal;
        var tops = new List<List<(double X, double Y)?>>();
        for (var k = 0; k < group.Series.Count; k++)
        {
            var series = group.Series[k];
            var points = SeriesPoints(group, k, category, value, stack);
            points.RemoveRange(points.Count - category.Ahead, category.Ahead);
            tops.Add(points);
            // Dates without data (fillers) take the line between their neighbors' points.
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i] != null || !series.Fillers.Contains(i))
                    continue;
                var before = Enumerable.Range(0, i).Reverse().FirstOrDefault(j => points[j] != null && !series.Fillers.Contains(j), -1);
                var after = Enumerable.Range(i + 1, points.Count - i - 1).FirstOrDefault(j => points[j] != null && !series.Fillers.Contains(j), -1);
                if (before < 0 || after < 0)
                    continue;
                var t = (double)(i - before) / (after - before);
                var (a, b) = (points[before]!.Value, points[after]!.Value);
                points[i] = (a.X + (b.X - a.X) * t, a.Y + (b.Y - a.Y) * t);
            }
            var top = points.Select((p, i) => p ?? (horizontal ? (category.Center(i), baseline[i]) : (baseline[i], category.Center(i)))).ToList();
            var d = new StringBuilder();
            for (var i = 0; i < top.Count; i++)
                d.Append(i == 0 ? 'M' : 'L').Append(Px(top[i].X)).Append(' ').Append(Px(top[i].Y));
            for (var i = top.Count - 1; i >= 0; i--)
            {
                var b = horizontal ? (category.Center(i), baseline[i]) : (baseline[i], category.Center(i));
                d.Append('L').Append(Px(b.Item1)).Append(' ').Append(Px(b.Item2));
            }
            d.Append('Z');
            var area = Bounds(top.Concat(top.Select((_, i) => horizontal ? (category.Center(i), baseline[i]) : (baseline[i], category.Center(i)))));
            var plot = Spanned(category, value);
            var drawn = svg.Length;
            svg.Append(ShapePart(series, -1, Around(area), PointFill(group, series, -1), PointOutline(series, -1), (f, o) => $"<path d=\"{d}\"{FillOver(f, area)}{StrokeOver(o, area)}/>"));
            if (top.Exists(p => !Lies(p, plot)))
                CutFrom(svg, drawn, plot);
            for (var i = 0; Marked && i < top.Count; i++)
                svg.Append(Spot(series, i, top[i], horizontal ? (category.Center(i), baseline[i]) : (baseline[i], category.Center(i))));
            // Labels stand in the middle of the area at their category (measured in print: c-chartstyles, style 285).
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i] is not { } at || series.Values.ElementAtOrDefault(i) is not { } raw || DataLabel(group, series, i) is not { } spec)
                    continue;
                var label = LabelText(spec, series, i, raw, 0);
                var (w, h) = LabelSize(spec, label);
                var (x, y) = horizontal ? (at.X, (value.Held(at.Y) + value.Held(baseline[i])) / 2) : ((value.Held(at.X) + value.Held(baseline[i])) / 2, at.Y);
                var placed = Moved(spec, new Box(x - w / 2, y - h / 2, w, h));
                var start = dataLabels.Length;
                LeaderTo(spec, placed, [horizontal ? (at.X, value.Held(at.Y)) : (value.Held(at.X), at.Y)]);
                DrawLabel(spec, label, placed.X, placed.Y, start, group.Stacked ? (x, y) : horizontal ? (at.X, value.Held(at.Y)) : (value.Held(at.X), at.Y));
            }
            if (group.Stacked)
            {
                for (var i = 0; i < top.Count; i++)
                    baseline[i] = horizontal ? top[i].Y : top[i].X;
            }
        }
        if (Classic)
            svg.Append(StockElements(group, category, value, tops));
        return svg.ToString();
    }

    readonly Dictionary<ChartGroup, double> largestBubbles = [];

    /// <summary>The size of a bubble: c:bubbleSize, else 1.</summary>
    static double BubbleSize(ChartSeries series, int point) =>
        series.BubbleSizes.Count == 0 ? 1 : series.BubbleSizes.ElementAtOrDefault(point) ?? 0;

    /// <summary>
    /// A bubble's diameter in points (catalog: chart.scatterBubble): the group's largest bubble takes 0.3 s of the
    /// length it measures against less itself, D = 0.3 s (L - D), s being c:bubbleScale / 100 and L
    /// <see cref="bubbleReference"/> (measured with Word's docx/local/bubble-*: 28.17, 49.82, 67.01 and 80.96 pt at 50,
    /// 100, 150 and 200 %, L = 215.9 pt, within 0.003 pt; at 100 % PowerPoint's charts-more and charts-details); the
    /// others scale by area (c:sizeRepresents="area") or width. Those below zero are drawn if the group shows them (c:showNegBubbles).
    /// </summary>
    double BubbleDiameter(ChartGroup group, double size)
    {
        var below = model.Says(group.Element, "showNegBubbles");
        double Shown(double of) => below ? Math.Abs(of) : of;
        size = Shown(size);
        // Looked for once a group: a chart may hold thousands of bubbles.
        if (!largestBubbles.TryGetValue(group, out var largest))
            largestBubbles[group] = largest = group.Series.SelectMany(s => Enumerable.Range(0, s.Values.Count).Select(i => Shown(BubbleSize(s, i)))).DefaultIfEmpty(0).Max();
        if (largest <= 0 || size <= 0)
            return 0;
        var scale = BubbleScale(group);
        var full = 0.3 * scale * bubbleReference / (1 + 0.3 * scale);
        return ChartModel.Val(group.Element, "sizeRepresents") == "w" ? full * size / largest : full * Math.Sqrt(size / largest);
    }

    /// <summary>A bubble group's c:bubbleScale as a fraction (1 at the default 100 %).</summary>
    static double BubbleScale(ChartGroup group) => (ChartModel.Number(group.Element, "bubbleScale") ?? 100) / 100;

    string Bubbles(ChartGroup group, AxisLayout xAxis, AxisLayout yAxis)
    {
        var svg = new StringBuilder();
        foreach (var series in group.Series)
        {
            for (var i = 0; i < series.Values.Count; i++)
            {
                var x = series.XValues.Count > 0 ? series.XValues.ElementAtOrDefault(i) : i + 1;
                var d = BubbleDiameter(group, BubbleSize(series, i));
                if (x is not { } xv || series.Values[i] is not { } yv || d <= 0)
                    continue;
                // Excel shows the bubbles whose middle lies between the ends of the axes (measured: xlsx/print/c-outlines).
                if (Classic && (!xAxis.Holds(xv) || !yAxis.Holds(yv)))
                    continue;
                var (cx, cy, r) = (xAxis.Map(xv), yAxis.Map(yv), d / 2);
                // One below zero is white with a black line, whether the series inverts them or not (measured in Excel).
                var (fill, outline) = BubbleSize(series, i) < 0 ? BelowZero(series, i) : (PointFill(group, series, i), PointOutline(series, i));
                // Excel draws the outline of a bubble inside of it (measured: xlsx/print/c-outlines).
                var inside = Classic && outline is { Visible: true } ? Math.Min(outline.WidthEmu / Units.EmuPerPoint / 2, r / 2) : 0;
                svg.Append(ShapePart(series, i, new Box(cx - r, cy - r, d, d), fill, outline,
                    (f, o) => $"<circle cx=\"{Px(cx)}\" cy=\"{Px(cy)}\" r=\"{Px(r - inside)}\"{FillOver(f, (cx - r, cy - r, d, d))}{StrokeOver(o, (cx - r, cy - r, d, d))}/>"));
                if (DataLabel(group, series, i) is { } spec)
                    LabelAtPoint(spec, LabelText(spec, series, i, yv, 0), cx, cy, spec.Position ?? "r", r + BubbleLabelGap, RingPart(cx, cy, r, 0, 0, 360));
            }
        }
        return svg.ToString();
    }

    string Scatter(ChartGroup group, AxisLayout xAxis, AxisLayout yAxis)
    {
        if (group.IsBubble)
            return Bubbles(group, xAxis, yAxis);
        var svg = new StringBuilder();
        var plot = Spanned(xAxis, yAxis);
        foreach (var series in group.Series)
        {
            var points = new List<(double X, double Y)?>();
            for (var i = 0; i < series.Values.Count; i++)
            {
                var x = series.XValues.Count > 0 ? series.XValues.ElementAtOrDefault(i) : i + 1;
                var y = series.Values[i] ?? (BlanksAs == "zero" ? 0 : null);
                if (x is not { } xv || y is not { } yv)
                {
                    points.Add(null);
                    continue;
                }
                points.Add((xAxis.Map(xv), yAxis.Map(yv)));
            }
            var outline = SeriesOutline(group, series);
            // A line shows whatever the c:scatterStyle says (measured in all three programs: xlsx/print/c-leftout).
            if (outline is { Visible: true })
                svg.Append(SeriesLine(series, points, outline, model.Says(series.Element, "smooth"), plot));
            svg.Append(MarkersOf(group, series, points, outline, p => Lies(p, plot), _ => -1)).Append(Spots(series, points));
            for (var i = 0; Classic && i < points.Count; i++)
            {
                if (points[i] is { } p && series.Values[i] is { } raw && !Beyond(yAxis, raw) && DataLabel(group, series, i) is { } spec)
                    LabelAtPoint(spec, LabelText(spec, series, i, raw, 0), Held(p, plot).X, Held(p, plot).Y, spec.Position ?? "r", BesidePoint(group, series, i, outline));
            }
        }
        return svg.ToString();
    }

    // ---------------------------------------------------------------- what lies beyond the axes

    /// <summary>The plot area two axes span.</summary>
    static Box Spanned(AxisLayout one, AxisLayout other)
    {
        var (across, up) = one.Axis.Horizontal ? (one, other) : (other, one);
        return new Box(Math.Min(across.Start, across.End), Math.Min(up.Start, up.End), Math.Abs(across.End - across.Start), Math.Abs(up.End - up.Start));
    }

    /// <summary>Whether a point lies in the plot area.</summary>
    static bool Lies((double X, double Y) p, Box plot) =>
        p.X >= plot.X - 1e-6 && p.X <= plot.Right + 1e-6 && p.Y >= plot.Y - 1e-6 && p.Y <= plot.Bottom + 1e-6;

    /// <summary>The point of the plot area next to one beyond.</summary>
    static (double X, double Y) Held((double X, double Y) p, Box plot) =>
        (Math.Clamp(p.X, plot.X, Math.Max(plot.X, plot.Right)), Math.Clamp(p.Y, plot.Y, Math.Max(plot.Y, plot.Bottom)));

    /// <summary>
    /// The start of a group of which only what lies in the plot area is seen: a pixel more on its right and below (measured
    /// in print on lines, areas, columns and bubbles beyond the ends of the axes: xlsx/print/c-beyond, c-outlines).
    /// </summary>
    string Cut(Box plot)
    {
        var id = paint.NewId("c");
        defs.Append($"<clipPath id=\"{id}\"><rect x=\"{Px(plot.X)}\" y=\"{Px(plot.Y)}\" width=\"{Px(plot.W + 0.75)}\" height=\"{Px(plot.H + 0.75)}\"/></clipPath>");
        return $"<g clip-path=\"url(#{id})\">";
    }

    /// <summary>Cuts what <paramref name="svg"/> gained since <paramref name="start"/> at the plot area.</summary>
    void CutFrom(StringBuilder svg, int start, Box plot)
    {
        if (svg.Length > start)
            svg.Insert(start, Cut(plot)).Append("</g>");
    }

    /// <summary>Whether a series shows a line key in the legend and the data table: it draws a visible line.</summary>
    bool LineKey(ChartGroup group, ChartSeries series) =>
        group.HasLines && SeriesOutline(group, series) is { Visible: true };

    /// <summary>
    /// How blank cells show (c:dispBlanksAs, catalog: chart.part): as zero, also where nothing is said, but as gaps then in the
    /// files of Office 2007; as gaps, or spanned by the line (measured: spanned blanks get no marker).
    /// </summary>
    string BlanksAs => model.Chart.Element(Ns.C + "dispBlanksAs") is { } blanks ? blanks.Attribute("val")?.Value ?? "zero" : model.LeftOutIsNo ? "gap" : "zero";

    /// <summary>A line's points with blanks dropped where the line spans them.</summary>
    // ---------------------------------------------------------------- build steps

    /// <summary>
    /// A point's markup (bar, slice, marker, label, line segment) or, with point -1, a whole series' (area, error bars,
    /// trendline), tagged for the slide show's chart builds (catalog: animation.build): data-ser is the series' place
    /// in plot order (a:chart seriesIdx), data-pt its category (categoryIdx). Untagged parts are the chart's
    /// background (bldStep gridLegend).
    /// </summary>
    string Part(ChartSeries series, int point, string markup) =>
        markup.Length == 0 ? "" : PartStart(plotOrder.GetValueOrDefault(series), point) + markup + "</g>";

    /// <summary>Wraps what <paramref name="svg"/> gained since <paramref name="start"/> as a part (see <see cref="Part"/>).</summary>
    void WrapPart(StringBuilder svg, int start, ChartSeries series, int point)
    {
        if (svg.Length == start)
            return;
        svg.Insert(start, PartStart(plotOrder.GetValueOrDefault(series), point));
        svg.Append("</g>");
    }

    static string PartStart(int series, int point) =>
        point >= 0 ? $"<g data-ser=\"{series}\" data-pt=\"{point}\">" : $"<g data-ser=\"{series}\">";

    /// <summary>
    /// A series' line in segments, each with the category it ends at (a category build draws the line up to the
    /// category; measured on PowerPoint's video). Lines a segment would join differently (other caps or joins than
    /// round, dashes) stay whole, with the series.
    /// </summary>
    string SeriesLine(ChartSeries series, List<(double X, double Y)?> points, Outline outline, bool smooth, Box plot)
    {
        // Lines end where the plot area does, those along an axis by half their width.
        var half = outline.WidthEmu / Units.EmuPerPoint / 2;
        var room = new Box(plot.X + half, plot.Y + half, plot.W - 2 * half, plot.H - 2 * half);
        var (cut, close) = points.Exists(p => p is { } q && !Lies(q, room)) ? (Cut(plot), "</g>") : ("", "");
        var stroke = StrokeOver(outline, Bounds(points.Where(p => p != null).Select(p => p!.Value)));
        var indexed = points.Select((p, i) => p is { } q ? (Index: i, q.X, q.Y) : ((int Index, double X, double Y)?)null)
            .Where((_, i) => !series.Fillers.Contains(i)).ToList();
        if (BlanksAs == "span")
            indexed = indexed.Where(p => p != null).ToList();
        var pieces = new List<(int Point, string Path)>();
        var whole = outline.Dash != "solid" || outline.Cap != "rnd" || outline.Join != "round";
        foreach (var run in Runs(indexed))
        {
            var snapped = run.Select(p => SnapPoint((p.X, p.Y), outline)).ToList();
            if (Varied(groupOf[series]) || Classic && run.Exists(p => SegmentLine(series, p.Index) != null))
            {
                for (var j = 1; j < run.Count; j++)
                {
                    if (SeriesOutline(groupOf[series], series, run[j].Index) is { Visible: true } segment)
                        pieces.Add((run[j].Index, $"<path d=\"{SegmentData(snapped, j, smooth)}\" fill=\"none\"{paint.Stroke(segment, 0, 0, defs)}/>"));
                }
                continue;
            }
            if (whole)
            {
                pieces.Add((-1, $"<path d=\"{PathData(snapped, smooth)}\" fill=\"none\"{stroke}/>"));
                continue;
            }
            for (var j = 1; j < run.Count; j++)
                pieces.Add((run[j].Index, $"<path d=\"{SegmentData(snapped, j, smooth)}\" fill=\"none\"{stroke}/>"));
        }
        return Part(series, -1, LineGlow(series, string.Concat(pieces.Select(p => p.Path)), Around(Bounds(points.Where(p => p != null).Select(p => p!.Value))), plot))
               + string.Concat(pieces.Select(p => Part(series, p.Point, cut + p.Path + close)));
    }

    static IEnumerable<List<T>> Runs<T>(List<T?> points) where T : struct
    {
        var run = new List<T>();
        foreach (var p in points)
        {
            if (p is { } point)
            {
                run.Add(point);
                continue;
            }
            if (run.Count > 0) yield return run;
            run = [];
        }
        if (run.Count > 0) yield return run;
    }

    /// <summary>
    /// Path data through the points; smoothed lines use Catmull-Rom splines converted to Béziers, the ends continued
    /// by mirroring their neighbors (measured: the last segment of a smoothed scatter line leaves its point a third
    /// of the way back to the previous one).
    /// </summary>
    static string PathData(List<(double X, double Y)> points, bool smooth)
    {
        var d = new StringBuilder($"M{Px(points[0].X)} {Px(points[0].Y)}");
        for (var i = 1; i < points.Count; i++)
            d.Append(Segment(points, i, smooth));
        return d.ToString();
    }

    /// <summary>The segment from point i − 1 to point i on its own.</summary>
    static string SegmentData(List<(double X, double Y)> points, int i, bool smooth) =>
        $"M{Px(points[i - 1].X)} {Px(points[i - 1].Y)}" + Segment(points, i, smooth);

    static string Segment(List<(double X, double Y)> points, int i, bool smooth)
    {
        if (!smooth || points.Count < 3)
            return $"L{Px(points[i].X)} {Px(points[i].Y)}";
        var p1 = points[i - 1];
        var p2 = points[i];
        (double X, double Y) p0 = i >= 2 ? points[i - 2] : (2 * p1.X - p2.X, 2 * p1.Y - p2.Y);
        (double X, double Y) p3 = i + 1 < points.Count ? points[i + 1] : (2 * p2.X - p1.X, 2 * p2.Y - p1.Y);
        const double t = 1.0 / 6;
        var c1 = (p1.X + (p2.X - p0.X) * t, p1.Y + (p2.Y - p0.Y) * t);
        var c2 = (p2.X - (p3.X - p1.X) * t, p2.Y - (p3.Y - p1.Y) * t);
        return $"C{Px(c1.Item1)} {Px(c1.Item2)} {Px(c2.Item1)} {Px(c2.Item2)} {Px(p2.X)} {Px(p2.Y)}";
    }

    /// <summary>The marker of a line or scatter series, or null when markers are off.</summary>
    XElement? Marker(ChartGroup group, ChartSeries series)
    {
        if (group.IsBubble)
            return null;
        var own = series.Element.Element(Ns.C + "marker");
        var symbol = ChartModel.Val(own, "symbol");
        if (symbol == "none")
            return null;
        if (own != null && symbol != null)
            return own;
        // Points and radars have them whatever their c:scatterStyle or c:radarStyle says (measured in all three programs: xlsx/print/c-leftout, c-radarlabels).
        var groupMarkers = group.IsScatter
            || (group.IsRadar
                ? !group.IsFilledRadar
                // A line chart shows markers unless the flag says no (measured: LibreOffice's tdf105517, xlsx/print/c-leftout and
                // c-leftout07); stock charts have none.
                : group.Type == "lineChart" ? ChartModel.Val(group.Element, "marker") is not ("0" or "false") : model.Says(group.Element, "marker", missing: false));
        return groupMarkers ? own ?? new XElement(Ns.C + "marker") : null;
    }

    /// <summary>
    /// How far a label stands from its point: as far from its marker as from the end of a bar, and where it has none as if it had one of 5 pt
    /// (measured in all three programs with markers of 4 to 14 pt and without: xlsx/print/c-keys).
    /// </summary>
    double BesidePoint(ChartGroup group, ChartSeries series, int point, Outline? line)
    {
        var usual = Marker(group, series);
        var marker = PointMarker(series, point, usual);
        return LabelOffset + (marker != null ? MarkerSize(marker, line) : ChartModel.Number(series.Element.Element(Ns.C + "marker"), "size") ?? 5) / 2;
    }

    double MarkerSize(XElement marker, Outline? seriesLine) => Math.Clamp(ChartModel.Number(marker, "size") ?? (legacy != null ? LegacyMarkerSize(seriesLine) : 5), 2, 72);

    /// <summary>The square around a marker at a point.</summary>
    Box MarkerRoom(XElement marker, (double X, double Y) at, Outline? seriesLine)
    {
        var size = MarkerSize(marker, seriesLine);
        return new Box(at.X - size / 2, at.Y - size / 2, size, size);
    }

    /// <param name="keySize">The font size of the legend whose key the marker is: keys cap its size and edge (see <see cref="KeyMarker"/>).</param>
    /// <param name="edge">The color of the edge where it is not that of the line: that of the point, where the colors vary.</param>
    string DrawMarker(XElement marker, int seriesIndex, double x, double y, Fill seriesFill, Outline? seriesLine, double? keySize = null, RgbColor? edge = null)
    {
        var symbol = ChartModel.Val(marker, "symbol") ?? MarkerCycle[seriesIndex % MarkerCycle.Length];
        if (symbol == "auto") symbol = MarkerCycle[seriesIndex % MarkerCycle.Length];
        var size = MarkerSize(marker, seriesLine);
        if (keySize is { } key)
            size = Math.Min(size, KeyMarker(key));
        var spPr = marker.Element(Ns.C + "spPr");
        var fill = FillReader.FindFill(spPr) is { } f ? ReadFill(f) : seriesFill is NoFill ? new SolidFill(seriesLine?.Fill is SolidFill sf ? sf.Color : RgbColor.Black) : seriesFill;
        var layers = new List<(XElement, ColorContext)>();
        if (legacy != null)
            layers.Add(LegacyMarkerEdge(edge ?? (seriesLine is { Visible: true, Fill: SolidFill lineFill } ? lineFill.Color : AutoColor(seriesIndex))));
        if (spPr?.Element(Ns.A + "ln") is { } ln)
            layers.Add((ln, colors));
        var line = layers.Count > 0
            ? OutlineReader.Merge(layers)
            : seriesLine is { Visible: true } ? seriesLine with { WidthEmu = 9525, Dash = "solid" } : null;
        if (keySize is { } font && line != null)
            line = line with { WidthEmu = Math.Min(line.WidthEmu, KeyLine(font) * 12700) };
        if (symbol == "picture")
            return PictureMarker(marker, line, x, y, keySize);
        // A dot is a small circle half the marker size (measured).
        var r = symbol == "dot" ? size / 4 : size / 2;
        // Picture patterns start at the marker's own origin: it is drawn there and moved into place.
        var place = "";
        if (fill is PictureFill)
        {
            place = $" transform=\"translate({Px(x - r)} {Px(y - r)})\"";
            (x, y) = (r, r);
        }
        string d = ChartRemarks.Read(marker, "symbol") switch
        {
            // The marks other programs have.
            "arrow-down" => $"M{Px(x - r)} {Px(y - r)}L{Px(x + r)} {Px(y - r)}L{Px(x)} {Px(y + r)}Z",
            "arrow-right" => $"M{Px(x - r)} {Px(y - r)}L{Px(x + r)} {Px(y)}L{Px(x - r)} {Px(y + r)}Z",
            "arrow-left" => $"M{Px(x + r)} {Px(y - r)}L{Px(x + r)} {Px(y + r)}L{Px(x - r)} {Px(y)}Z",
            "bow-tie" => $"M{Px(x - r)} {Px(y - r)}L{Px(x)} {Px(y)}L{Px(x + r)} {Px(y - r)}L{Px(x + r)} {Px(y + r)}L{Px(x)} {Px(y)}L{Px(x - r)} {Px(y + r)}Z",
            "hourglass" => $"M{Px(x - r)} {Px(y - r)}L{Px(x + r)} {Px(y - r)}L{Px(x)} {Px(y)}L{Px(x + r)} {Px(y + r)}L{Px(x - r)} {Px(y + r)}L{Px(x)} {Px(y)}Z",
            "star" => $"M{Px(x)} {Px(y - r)}L{Px(x + r / 4)} {Px(y - r / 4)}L{Px(x + r)} {Px(y)}L{Px(x + r / 4)} {Px(y + r / 4)}L{Px(x)} {Px(y + r)}L{Px(x - r / 4)} {Px(y + r / 4)}L{Px(x - r)} {Px(y)}L{Px(x - r / 4)} {Px(y - r / 4)}Z",
            "vertical-bar" => $"M{Px(x - size / 10)} {Px(y - r)}h{Px(size / 5)}v{Px(size)}h{Px(-size / 5)}Z",
            _ => "",
        };
        if (d.Length == 0)
            d = symbol switch
        {
            // A dot is the right half of a dash (measured in Excel: 1.44 x 0.6 pt at size 3).
            "dot" when Classic => $"M{Px(x)} {Px(y - size / 10)}h{Px(size / 2)}v{Px(size / 5)}h{Px(-size / 2)}Z",
            "circle" or "dot" => $"M{Px(x - r)} {Px(y)}a{Px(r)} {Px(r)} 0 1 0 {Px(2 * r)} 0a{Px(r)} {Px(r)} 0 1 0 {Px(-2 * r)} 0Z",
            "square" => $"M{Px(x - r)} {Px(y - r)}h{Px(size)}v{Px(size)}h{Px(-size)}Z",
            "diamond" => $"M{Px(x)} {Px(y - r)}L{Px(x + r)} {Px(y)}L{Px(x)} {Px(y + r)}L{Px(x - r)} {Px(y)}Z",
            "triangle" => $"M{Px(x)} {Px(y - r)}L{Px(x + r)} {Px(y + r)}L{Px(x - r)} {Px(y + r)}Z",
            "x" => $"M{Px(x - r)} {Px(y - r)}L{Px(x + r)} {Px(y + r)}M{Px(x + r)} {Px(y - r)}L{Px(x - r)} {Px(y + r)}",
            "plus" => $"M{Px(x - r)} {Px(y)}L{Px(x + r)} {Px(y)}M{Px(x)} {Px(y - r)}L{Px(x)} {Px(y + r)}",
            "star" => $"M{Px(x - r)} {Px(y - r)}L{Px(x + r)} {Px(y + r)}M{Px(x + r)} {Px(y - r)}L{Px(x - r)} {Px(y + r)}M{Px(x)} {Px(y - r)}L{Px(x)} {Px(y + r)}",
            "dash" => $"M{Px(x - r)} {Px(y - size / 10)}h{Px(size)}v{Px(size / 5)}h{Px(-size)}Z",
            _ => "",
        };
        if (d.Length == 0)
            return "";
        var open = symbol is "x" or "plus" or "star";
        return open
            ? $"<path{place} d=\"{d}\" fill=\"none\"{paint.Stroke(line ?? new Outline(9525, fill, "solid", "flat", "round", 8, "sng"), 0, 0, defs)}/>"
            : $"<path{place} d=\"{d}\"{FillOver(fill, (x - r, y - r, 2 * r, 2 * r))}{paint.Stroke(line, 0, 0, defs)}/>";
    }

    /// <summary>
    /// A marker that is a picture has the picture's own size, whatever the file says of the marker's: its longer side is a point shorter, in the legend as long as other keys (measured in Excel: 29 by
    /// 14.5 pt for 40 by 20 pixels, 149 by 74.5 for 200 by 100, both 6 by 3 beside names of 10 pt). One without a picture is not drawn.
    /// </summary>
    string PictureMarker(XElement marker, Outline? line, double x, double y, double? keySize)
    {
        if (FillReader.FindFill(marker.Element(Ns.C + "spPr")) is not { } own || ReadFill(own) is not PictureFill { NaturalSize: { W: > 0, H: > 0 } natural } picture)
            return "";
        var longer = keySize is { } key ? KeyMarker(key) : Math.Max(2, Math.Max(natural.W, natural.H) * 0.75 - 1);
        var (w, h) = (longer * natural.W / Math.Max(natural.W, natural.H), longer * natural.H / Math.Max(natural.W, natural.H));
        return Rect(new Box(x - w / 2, y - h / 2, w, h), picture, line, snap: false);
    }

    // ---------------------------------------------------------------- trendlines and error bars

    /// <summary>Maps a series' data coordinates (x: the category number from 1, or the scatter x value) to the plot.</summary>
    sealed record SeriesFrame(Func<double, double, (double X, double Y)> Point, bool ValueVertical);

    static SeriesFrame CategoryFrame(AxisLayout category, AxisLayout value)
    {
        var step = category.Categories > 1 ? category.Center(1) - category.Center(0) : 0;
        return new SeriesFrame((x, y) =>
        {
            var c = category.Center(0) + (x - 1) * step;
            var v = value.Map(y);
            return category.Axis.Horizontal ? (c, v) : (v, c);
        }, category.Axis.Horizontal);
    }

    static SeriesFrame ScatterFrame(AxisLayout xAxis, AxisLayout yAxis) => new((x, y) => (xAxis.Map(x), yAxis.Map(y)), true);

    /// <summary>The points of a series with values: x is the category number (from 1) or the scatter x value.</summary>
    static List<(int Index, double X, double Y)> DataPoints(ChartGroup group, ChartSeries series)
    {
        var points = new List<(int, double, double)>();
        for (var i = 0; i < series.Values.Count; i++)
        {
            var x = group.IsScatter && series.XValues.Count > 0 ? series.XValues.ElementAtOrDefault(i) : i + 1;
            if (x is { } xv && series.Values[i] is { } yv)
                points.Add((i, xv, yv));
        }
        return points;
    }

    /// <summary>
    /// A fitted trendline (catalog: chart.analysis): a function of x, or the points of a moving average; the
    /// equation as text runs (superscript runs flagged) and R².
    /// </summary>
    sealed record Trend(Func<double, double?>? At, List<(double X, double Y)>? Points, List<(string Text, bool Superscript)> Equation, double? RSquared);

    /// <summary>Least squares w = a·u + b, or w = a·u + b₀ with a fixed intercept; R² in the fitted space.</summary>
    static (double A, double B, double R2) LeastSquares(List<(double U, double W)> p, double? fixedB)
    {
        if (fixedB is { } b0)
        {
            var suu = p.Sum(q => q.U * q.U);
            var a0 = suu == 0 ? 0 : p.Sum(q => q.U * (q.W - b0)) / suu;
            var residual = p.Sum(q => Math.Pow(q.W - (a0 * q.U + b0), 2));
            var total = p.Sum(q => Math.Pow(q.W - b0, 2));
            return (a0, b0, total == 0 ? 1 : 1 - residual / total);
        }
        var mu = p.Average(q => q.U);
        var mw = p.Average(q => q.W);
        var su = p.Sum(q => (q.U - mu) * (q.U - mu));
        var a = su == 0 ? 0 : p.Sum(q => (q.U - mu) * (q.W - mw)) / su;
        var b = mw - a * mu;
        var res = p.Sum(q => Math.Pow(q.W - (a * q.U + b), 2));
        var tot = p.Sum(q => Math.Pow(q.W - mw, 2));
        return (a, b, tot == 0 ? 1 : 1 - res / tot);
    }

    /// <summary>Polynomial least squares of the given order through normal equations (c[0] fixed when given).</summary>
    static double[]? Polynomial(List<(int Index, double X, double Y)> data, int order, double? intercept)
    {
        var first = intercept != null ? 1 : 0;
        var n = order + 1 - first;
        var m = new double[n, n + 1];
        foreach (var (_, x, y) in data)
        {
            var target = y - (intercept ?? 0);
            for (var r = 0; r < n; r++)
            {
                for (var c = 0; c < n; c++)
                    m[r, c] += Math.Pow(x, r + first + c + first);
                m[r, n] += Math.Pow(x, r + first) * target;
            }
        }
        for (var col = 0; col < n; col++)
        {
            var pivot = Enumerable.Range(col, n - col).MaxBy(r => Math.Abs(m[r, col]));
            if (Math.Abs(m[pivot, col]) < 1e-300)
                return null;
            for (var c = 0; c <= n; c++) (m[col, c], m[pivot, c]) = (m[pivot, c], m[col, c]);
            for (var r = 0; r < n; r++)
            {
                if (r == col) continue;
                var f = m[r, col] / m[col, col];
                for (var c = col; c <= n; c++) m[r, c] -= f * m[col, c];
            }
        }
        var coefficients = new double[order + 1];
        coefficients[0] = intercept ?? 0;
        for (var r = 0; r < n; r++)
            coefficients[r + first] = m[r, n] / m[r, r];
        return coefficients;
    }

    static Trend? Fit(XElement trendline, List<(int Index, double X, double Y)> data, Func<double, string> number, Func<double, string>? power = null)
    {
        var type = ChartModel.Val(trendline, "trendlineType") ?? "linear";
        power ??= number;
        var intercept = ChartModel.Number(trendline, "intercept");
        if (data.Count < 2)
            return null;
        string Signed(double v) => v < 0 ? " - " + number(-v) : " + " + number(v);
        // What is nothing beside the values is left out, and so is a factor of 1 (measured: xlsx/print/k-dates: y = x + 0,5 also for a parabola, y = -x).
        var (widest, tallest) = (data.Max(p => Math.Abs(p.X)), data.Max(p => Math.Abs(p.Y)));
        bool Nothing(double v, int power) => Math.Abs(v) * Math.Pow(widest, power) <= 1e-12 * tallest;
        string Factor(double v) => Math.Abs(v - 1) < 1e-12 ? "" : Math.Abs(v + 1) < 1e-12 ? "-" : number(v);
        switch (type)
        {
            case "movingAvg":
            {
                var period = Math.Max(2, (int)(ChartModel.Number(trendline, "period") ?? 2));
                var points = new List<(double X, double Y)>();
                // LibreOffice can put them above the middle of their values or the mean of their places, too.
                var kind = ChartRemarks.Read(trendline, "moving");
                for (var i = period - 1; i < data.Count; i++)
                {
                    var those = data.Skip(i - period + 1).Take(period).ToList();
                    points.Add((kind switch { "central" => those[(period - 1) / 2].X, "averaged-abscissa" => those.Average(p => p.X), _ => data[i].X }, those.Average(p => p.Y)));
                }
                return points.Count < 2 ? null : new Trend(null, points, [], null);
            }
            case "poly":
            {
                var order = Math.Clamp((int)(ChartModel.Number(trendline, "order") ?? 2), 2, 6);
                if (Polynomial(data, order, intercept) is not { } c)
                    return null;
                double Value(double x) => Enumerable.Range(0, c.Length).Sum(k => c[k] * Math.Pow(x, k));
                var terms = new List<(string, bool)> { ("y = ", false) };
                for (var k = order; k >= 0; k--)
                {
                    if (Nothing(c[k], k) && (k > 0 || terms.Count > 1))
                        continue;
                    var leads = terms.Count == 1;
                    terms.Add((k == 0 ? leads ? number(c[k]) : Signed(c[k]) : leads ? Factor(c[k]) : (c[k] < 0 ? " - " : " + ") + Factor(Math.Abs(c[k])), false));
                    if (k >= 1) terms.Add(("x", false));
                    if (k >= 2) terms.Add((k.ToString(CultureInfo.InvariantCulture), true));
                }
                return new Trend(x => Value(x), null, terms, Likeness(data, Value));
            }
            case "exp":
            {
                var p = data.Where(d => d.Y > 0).Select(d => (d.X, Math.Log(d.Y))).ToList();
                if (p.Count < 2) return null;
                var (b, lnC, _) = LeastSquares(p, intercept is > 0 ? Math.Log(intercept.Value) : null);
                var c = Math.Exp(lnC);
                return new Trend(x => c * Math.Exp(b * x), null, [("y = " + Factor(c) + "e", false), (power(b) + "x", true)], Likeness(data, x => c * Math.Exp(b * x)));
            }
            case "log":
            {
                var p = data.Where(d => d.X > 0).Select(d => (Math.Log(d.X), d.Y)).ToList();
                if (p.Count < 2) return null;
                var (a, b, r2) = LeastSquares(p, null);
                return new Trend(x => x > 0 ? a * Math.Log(x) + b : null, null, [("y = " + Factor(a) + "ln(x)" + (Nothing(b, 0) ? "" : Signed(b)), false)], r2);
            }
            case "power":
            {
                var p = data.Where(d => d.X > 0 && d.Y > 0).Select(d => (Math.Log(d.X), Math.Log(d.Y))).ToList();
                if (p.Count < 2) return null;
                var (b, lnC, _) = LeastSquares(p, null);
                var c = Math.Exp(lnC);
                return new Trend(x => x > 0 ? c * Math.Pow(x, b) : null, null, [("y = " + Factor(c) + "x", false), (power(b), true)], Likeness(data, x => x > 0 ? c * Math.Pow(x, b) : 0));
            }
            default:
            {
                var (a, b, r2) = LeastSquares(data.Select(d => (d.X, d.Y)).ToList(), intercept);
                var text = "y = " + (Nothing(a, 1) ? number(b) : Factor(a) + "x" + (Nothing(b, 0) ? "" : Signed(b)));
                return new Trend(x => a * x + b, null, [(text, false)], r2);
            }
        }
    }

    /// <summary>How well a curve fits: the square of the correlation of what it says with the values themselves, also for exponents and powers (measured: xlsx/print/k-powers).</summary>
    static double Likeness(List<(int Index, double X, double Y)> data, Func<double, double> at)
    {
        var said = data.Select(p => at(p.X)).ToList();
        var (meanY, meanS) = (data.Average(p => p.Y), said.Average());
        var (yy, ss, ys) = (0.0, 0.0, 0.0);
        for (var i = 0; i < data.Count; i++)
        {
            var (y, s) = (data[i].Y - meanY, said[i] - meanS);
            (yy, ss, ys) = (yy + y * y, ss + s * s, ys + y * s);
        }
        return yy == 0 || ss == 0 ? 1 : ys * ys / yy / ss;
    }

    /// <summary>
    /// A number at a trendline, in the label's format. Without one it takes six characters beside its sign: 3519.6, 0.0317, 101496, and from a million on and below
    /// a ten thousandth 6E+09 and 1E-05 (measured: xlsx/print/k-powers). In an exponent the sign is one of the six: -0.455.
    /// </summary>
    static string TrendNumber(double value, XElement? label, CultureInfo culture, bool raised = false)
    {
        var format = label?.Element(Ns.C + "numFmt").Str("formatCode") ?? "General";
        if (format != "General" || value == 0 || !double.IsFinite(value))
            return NumberFormat.Format(value, format, culture);
        var digits = Math.Max(1, (int)Math.Floor(Math.Log10(Math.Abs(value))) + 1);
        var rounded = digits <= 6 ? Math.Round(value, Math.Max(0, (raised && value < 0 ? 4 : 5) - digits)) : value;
        return Math.Abs(value) < 0.00005 || Math.Abs(rounded) >= 1e6 ? value.ToString("0E+00", culture) : NumberFormat.Format(rounded, format, culture);
    }

    /// <summary>What stands at a trendline as one text: its equation and, on a line of its own, how well it fits; null where neither shows.</summary>
    internal static string? TrendWords(XElement trendline, List<(int Index, double X, double Y)> data, CultureInfo culture, bool leftOutIsNo)
    {
        var label = trendline.Element(Ns.C + "trendlineLbl");
        if (Fit(trendline, data, v => TrendNumber(v, label, culture), v => TrendNumber(v, label, culture, true)) is not { } trend)
            return null;
        var lines = new List<string>();
        if (ChartModel.Says(trendline, "dispEq", leftOutIsNo, null) && trend.Equation.Count > 0)
            lines.Add(string.Concat(trend.Equation.Select(t => t.Text)));
        if (ChartModel.Says(trendline, "dispRSqr", leftOutIsNo, null) && trend.RSquared is { } fits)
            lines.Add("R² = " + TrendNumber(fits, label, culture));
        return lines.Count == 0 ? null : string.Join('\n', lines);
    }

    /// <summary>The legend name of a trendline: c:name, else the type and the series name like Office.</summary>
    string TrendName(XElement trendline, ChartSeries series)
    {
        if (trendline.Element(Ns.C + "name")?.Value is { Length: > 0 } name)
            return name;
        return TrendName(ChartModel.Val(trendline, "trendlineType") ?? "linear", (int)(ChartModel.Number(trendline, "period") ?? 2), series.Name, German);
    }

    /// <summary>The name Office gives a trendline (the German ones measured: vbaexcel3/11, Trends).</summary>
    internal static string TrendName(string type, int period, string series, bool german)
    {
        var name = type switch
        {
            "exp" => "Expon.",
            "log" => "Log.",
            "poly" => "Poly.",
            "power" => german ? "Potenz" : "Power",
            "movingAvg" => period.ToString(CultureInfo.InvariantCulture) + (german ? " Periode gleit. Mittelw." : " per. Mov. Avg."),
            _ => "Linear",
        };
        return $"{name} ({series})";
    }

    bool German => culture.TwoLetterISOLanguageName == "de";

    /// <summary>The line at the mean of a series' values, which OpenDocument's charts can have; null for none.</summary>
    internal static XElement? MeanLine(ChartSeries series) => ChartRemarks.Piece(series.Element, "mean");

    /// <summary>What LibreOffice calls it in the legend.</summary>
    internal static string MeanName(string series, bool german) => $"{(german ? "Mittelwert" : "Mean")} ({series})";

    /// <summary>How it is drawn: like the series' own lines, unless it says more.</summary>
    Outline MeanOutline(XElement mean, ChartGroup group, ChartSeries series)
    {
        var color = SeriesOutline(group, series) is { Visible: true, Fill: SolidFill line } ? line.Color
            : PointFill(group, series, -1) is SolidFill fill ? fill.Color : AutoColor(series.Index);
        var automatic = new XElement(Ns.A + "ln", new XAttribute("w", "9525"), new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')))));
        var layers = new List<(XElement, ColorContext)> { (automatic, colors) };
        if (mean.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } own)
            layers.Add((own, colors));
        return OutlineReader.Merge(layers)!;
    }

    /// <summary>
    /// The line of a trendline: its own a:ln over the series color, 1.5 pt, round dots; in a legacy style over the
    /// theme's line style 1 in tx1 (measured, tdf127720: a 1 px black line in style 18, whose grid lines are gray).
    /// </summary>
    Outline TrendOutline(XElement trendline, ChartGroup group, ChartSeries series)
    {
        var color = SeriesOutline(group, series) is { Visible: true, Fill: SolidFill line } ? line.Color
            : PointFill(group, series, -1) is SolidFill fill ? fill.Color : AutoColor(series.Index);
        var automatic = new XElement(Ns.A + "ln", new XAttribute("w", "19050"), new XAttribute("cap", "rnd"),
            new XElement(Ns.A + "solidFill", new XElement(Ns.A + "srgbClr", new XAttribute("val", color.ToHex().TrimStart('#')))),
            new XElement(Ns.A + "prstDash", new XAttribute("val", "sysDot")));
        var layers = new List<(XElement, ColorContext)> { legacy != null ? ThemeLine(Scheme("tx1")) : (automatic, colors) };
        if (trendline.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } own)
            layers.Add((own, colors));
        return OutlineReader.Merge(layers)!;
    }

    /// <summary>Where the words at the trend lines were drawn: by the number of the series and the line's place among its own.</summary>
    readonly Dictionary<(int Series, int Line), Box> equations = [];

    /// <summary>
    /// The trendlines of a series, clipped to the plot area, with their equation and R² labels (see <see cref="TrendLabel"/>).
    /// </summary>
    string Trendlines(ChartGroup group, ChartSeries series, SeriesFrame frame, Box plot)
    {
        var svg = new StringBuilder();
        var data = DataPoints(group, series);
        if (MeanLine(series) is { } mean && data.Count > 0)
        {
            // From one edge of the plot area to the other.
            var (x, y) = frame.Point(data[0].X, data.Average(p => p.Y));
            List<(double X, double Y)> line = group.Horizontal ? [(x, plot.Y), (x, plot.Bottom)] : [(plot.X, y), (plot.Right, y)];
            svg.Append(Cut(plot)).Append(Effected(mean.Element(Ns.C + "spPr"), Polyline(line, MeanOutline(mean, group, series), closed: false), Around(Bounds(line)))).Append("</g>");
        }
        var number = -1;
        foreach (var trendline in series.Element.Elements(Ns.C + "trendline"))
        {
            number++;
            var label = trendline.Element(Ns.C + "trendlineLbl");
            string Number(double v) => TrendNumber(v, label, culture);
            if (Fit(trendline, data, Number, v => TrendNumber(v, label, culture, true)) is not { } trend)
                continue;
            var outline = TrendOutline(trendline, group, series);
            List<(double X, double Y)> curve;
            if (trend.Points != null)
            {
                curve = trend.Points.Select(p => frame.Point(p.X, p.Y)).ToList();
            }
            else
            {
                var (from, to) = (data.Min(p => p.X) - Periods(group, trendline, "backward"), data.Max(p => p.X) + Periods(group, trendline, "forward"));
                var linear = (ChartModel.Val(trendline, "trendlineType") ?? "linear") == "linear";
                var steps = linear ? 1 : 100;
                curve = [];
                for (var k = 0; k <= steps; k++)
                {
                    var x = from + (to - from) * k / steps;
                    if (trend.At!(x) is { } y && double.IsFinite(y))
                        curve.Add(frame.Point(x, y));
                }
            }
            if (curve.Count < 2)
                continue;
            svg.Append(Cut(plot)).Append(Mark(ChartPartKind.Trendline, Effected(trendline.Element(Ns.C + "spPr"), Polyline(curve, outline, closed: false), Around(Bounds(curve))), plotOrder.GetValueOrDefault(series), number)).Append("</g>");

            var showEquation = model.Says(trendline, "dispEq") && trend.Equation.Count > 0;
            var showR2 = model.Says(trendline, "dispRSqr") && trend.RSquared != null;
            if (!showEquation && !showR2)
                continue;
            var paragraphs = new List<XElement>();
            XElement Run(string value, bool superscript) => new(Ns.A + "r",
                superscript ? new XElement(Ns.A + "rPr", new XAttribute("baseline", "30000")) : null, new XElement(Ns.A + "t", value));
            if (showEquation)
                paragraphs.Add(new XElement(Ns.A + "p", trend.Equation.Select(t => Run(t.Text, t.Superscript))));
            if (showR2)
                paragraphs.Add(Classic ? new XElement(Ns.A + "p", Run("R² = " + Number(trend.RSquared!.Value), false))
                    : new XElement(Ns.A + "p", Run("R", false), Run("2", true), Run(" = " + Number(trend.RSquared!.Value), false)));
            // Beside the line's end, but above the middle of the last of the series' own columns, though the line goes through the
            // middle of all of them (measured in Excel with three series, two gaps, columns and bars).
            var end = curve[^1];
            if (trend.At != null && group.Type == "barChart")
            {
                var (offset, share) = BarShare(group, group.Series.IndexOf(series));
                var last = data.Max(p => p.X) + Periods(group, trendline, "forward") + offset + share / 2 - 0.5;
                if (trend.At(last) is { } height && double.IsFinite(height))
                    end = frame.Point(last, height);
            }
            var (said, box) = TrendLabel(label, new XElement(Ns.C + "rich", paragraphs), end, plot, ChartRemarks.Read(label, "place") == "corner" ? (curve.Min(p => p.X), curve.Min(p => p.Y)) : null);
            dataLabels.Append(Mark(ChartPartKind.TrendlineLabel, said, box, plotOrder.GetValueOrDefault(series), number));
            equations[(series.Index, number)] = box;
        }
        return svg.ToString();
    }

    /// <summary>The error bars of a series in a direction: x or y for scatter charts, else the value direction.</summary>
    static XElement? ErrorBars(ChartGroup group, ChartSeries series, bool alongX) =>
        series.Element.Elements(Ns.C + "errBars").FirstOrDefault(e => !group.IsScatter || (ChartModel.Val(e, "errDir") ?? "y") == (alongX ? "x" : "y"));

    /// <summary>
    /// The extents of the error bars of a series on its axis (catalog: chart.analysis): a fixed value, a percentage of
    /// the value, the standard error, custom values, or n standard deviations around the mean of all values (as
    /// Office draws them). In stacked groups they stand where the series lies on the others, whose places also give the mean
    /// and the deviation; amounts are shares there where values are.
    /// </summary>
    static List<(double Low, double Middle, double High)?> ErrorRanges(ChartGroup group, ChartSeries series, XElement errBars, bool alongX)
    {
        var own = !alongX ? series.Values : series.XValues.Count > 0 ? series.XValues : [.. Enumerable.Range(1, series.Values.Count).Select(i => (double?)i)];
        var (places, wholes) = alongX || group.IsScatter ? (own, null) : ChartStacks.Of(group, series);
        var kind = ChartModel.Val(errBars, "errValType") ?? "fixedVal";
        var amount = ChartModel.Number(errBars, "val") ?? (kind == "percentage" ? 5 : 1);
        var all = places.OfType<double>().ToList();
        var mean = all.Count == 0 ? 0 : all.Average();
        var deviation = all.Count < 2 ? 0 : Math.Sqrt(all.Sum(x => (x - mean) * (x - mean)) / (all.Count - 1));
        var (ups, downs) = kind == "cust" ? (ChartModel.Numbers(errBars.Element(Ns.C + "plus")).Values, ChartModel.Numbers(errBars.Element(Ns.C + "minus")).Values) : ([], []);
        var type = ChartModel.Val(errBars, "errBarType") ?? "both";
        return [.. places.Select<double?, (double, double, double)?>((place, i) =>
        {
            if (place is not { } center || own[i] is not { } value)
                return null;
            var part = wholes?[i] switch { null => 1, 0 => 0, var whole => 1 / whole.Value };
            var (plus, minus) = kind switch
            {
                "percentage" => (Math.Abs(value) * amount / 100 * part, Math.Abs(value) * amount / 100 * part),
                "stdDev" => (amount * deviation, amount * deviation),
                "stdErr" => (deviation / Math.Sqrt(all.Count), deviation / Math.Sqrt(all.Count)),
                "cust" => (Own(ups, i) * part, Own(downs, i) * part),
                _ => (amount * part, amount * part),
            };
            if (kind == "stdDev")
                center = mean;
            return (type is "both" or "minus" ? center - minus : center, center, type is "both" or "plus" ? center + plus : center);
        })];

        // A single number goes for all points; of several each for its own (measured in Excel).
        static double Own(List<double?> own, int point) => (own.Count == 1 ? own[0] : own.ElementAtOrDefault(point)) ?? 0;
    }

    /// <summary>
    /// Error bars with 4.5 pt end caps (measured), drawn under the series lines and markers, those of bars side by side each in the
    /// middle of its bar (measured: xlsx/print/c-errorbars). They end where the plot area does.
    /// </summary>
    string ErrorBarLines(ChartGroup group, ChartSeries series, SeriesFrame frame, Box plot, AxisLayout? category = null)
    {
        var svg = new StringBuilder();
        var beside = category != null && group is { IsBar: true, Stacked: false } && BarPlace(group, group.Series.IndexOf(series), category) is var (offset, width)
            ? Math.Sign(category.End - category.Start) * (offset + width / 2) + category.Boundary(0) - category.Center(0) : 0;
        var within = true;
        foreach (var alongX in group.IsScatter ? new[] { false, true } : [false])
        {
            if (ErrorBars(group, series, alongX) is not { } bars)
                continue;
            var outline = bars.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } ln ? OutlineReader.Merge([(ln, colors)])!
                : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");
            var caps = !model.Says(bars, "noEndCap");
            var start = svg.Length;
            var ranges = ErrorRanges(group, series, bars, alongX);
            foreach (var (i, x, y) in DataPoints(group, series))
            {
                if (ranges.ElementAtOrDefault(i) is not var (low, middle, high))
                    continue;
                // On an axis of powers a bar that would end below zero has no lower part (measured in Excel).
                var cut = Classic && low <= 0 && OnPowers(group, alongX);
                if (cut)
                    low = middle;
                var (a, b) = alongX ? (frame.Point(low, y), frame.Point(high, y)) : (frame.Point(x, low), frame.Point(x, high));
                if (beside != 0)
                    (a, b) = frame.ValueVertical ? ((a.X + beside, a.Y), (b.X + beside, b.Y)) : ((a.X, a.Y + beside), (b.X, b.Y + beside));
                // A bar ends at the end of the axis without a cap; one of a point beside the plot area is not seen.
                var (inA, inB) = (Lies(a, plot), Lies(b, plot));
                if (!Lies(frame.ValueVertical != alongX ? (a.X, plot.Y) : (plot.X, a.Y), plot) || a != b && Held(a, plot) == Held(b, plot))
                    continue;
                (a, b) = (Held(a, plot), Held(b, plot));
                svg.Append(Polyline([a, b], outline, closed: false));
                if (!caps)
                    continue;
                // The bar runs along the value direction; its caps across it.
                var vertical = Math.Abs(b.X - a.X) < Math.Abs(b.Y - a.Y) || a == b && frame.ValueVertical != alongX;
                foreach (var (end, show) in new[] { (a, low != middle && inA), (b, high != middle && inB) })
                {
                    if (!show)
                        continue;
                    var (from, to) = vertical ? ((end.X - 2.25, end.Y), (end.X + 2.25, end.Y)) : ((end.X, end.Y - 2.25), (end.X, end.Y + 2.25));
                    within &= Lies(from, plot) && Lies(to, plot);
                    svg.Append(Polyline([from, to], outline, closed: false));
                }
            }
            if (bars.Element(Ns.C + "spPr")?.Element(Ns.A + "effectLst") != null || Marked)
            {
                var drawn = svg.ToString(start, svg.Length - start);
                svg.Length = start;
                svg.Append(Mark(ChartPartKind.ErrorBars, Effected(bars.Element(Ns.C + "spPr"), drawn, plot), plotOrder.GetValueOrDefault(series), alongX ? 1 : 0));
            }
        }
        if (!within)
            CutFrom(svg, 0, plot);
        return svg.ToString();
    }

    // ---------------------------------------------------------------- surface (contour)

    /// <summary>The value axis of a 3D surface chart once laid out: its steps are the bands (measured: Word's surface).</summary>
    AxisScale? surfaceAxis;

    /// <summary>The value axis of a surface chart's bands: zero-based like value axes, but without headroom (measured).</summary>
    AxisScale SurfaceScale(ChartGroup group)
    {
        if (surfaceAxis is { } laidOut)
            return laidOut;
        var axis = model.Axes.FirstOrDefault(a => a.IsValue && group.AxisIds.Contains(a.Id));
        var values = group.Series.SelectMany(s => s.Values).Select(v => v ?? 0).ToList();
        var (dataMin, dataMax) = values.Count == 0 ? (0.0, 1.0) : (values.Min(), values.Max());
        var lo = axis?.Min ?? (dataMin >= 0 && dataMax - dataMin > dataMax / 6 ? 0 : dataMin);
        var hi = axis?.Max ?? dataMax;
        // 3D surfaces divide their (taller) value axis finer, like the axis of a 3D chart.
        var unit = axis?.MajorUnit is { } fixedUnit and > 0 ? fixedUnit : AxisScaling.NiceUnit(Math.Max(hi - lo, 1e-9), group.Type == "surface3DChart" ? 10 : 6);
        var min = axis?.Min ?? Math.Floor(AxisScale.Clean(lo / unit)) * unit;
        var max = axis?.Max ?? Math.Ceiling(AxisScale.Clean(hi / unit)) * unit;
        if (max <= min) max = min + unit;
        var scale = new AxisScale(AxisScale.Clean(min, unit), AxisScale.Clean(max, unit), unit, unit / 5);
        if (axis != null)
            Scales[axis.Id] = scale;
        return scale;
    }

    static List<(double Low, double High)> Bands(AxisScale scale)
    {
        var ticks = scale.Ticks().ToList();
        return ticks.Zip(ticks.Skip(1)).ToList();
    }

    string BandName(ChartGroup group, (double Low, double High) band)
    {
        var axis = model.Axes.FirstOrDefault(a => a.IsValue && group.AxisIds.Contains(a.Id));
        var format = axis?.OwnFormat ?? group.Series.FirstOrDefault()?.FormatAt(0) ?? "General";
        return NumberFormat.Format(band.Low, format, culture) + "-" + NumberFormat.Format(band.High, format, culture);
    }

    /// <summary>The look of band <paramref name="index"/> of its own (c:bandFmt).</summary>
    static XElement? BandLook(ChartGroup group, int index) => group.Element.Element(Ns.C + "bandFmts")?.Elements(Ns.C + "bandFmt")
        .FirstOrDefault(b => b.Element(Ns.C + "idx").Int("val") == index)?.Element(Ns.C + "spPr");

    /// <summary>
    /// The fill of band <paramref name="index"/>: its c:bandFmt's, else that of the first series, which all bands without one of
    /// their own take in all three programs whatever the other series have (measured: xlsx/print/c-solidaxes), else the automatic series colors.
    /// </summary>
    Fill BandFill(ChartGroup group, int index, int bands) =>
        (FillReader.FindFill(BandLook(group, index)) ?? FillReader.FindFill(group.Series.FirstOrDefault()?.SpPr)) is { } fill ? ReadFill(fill)
            : legacy != null ? LegacyBand(index, bands) : new SolidFill(AutoColor(index));

    /// <summary>
    /// The line of band <paramref name="index"/>: its c:bandFmt's or that of the first series (see <see cref="BandFill"/>), over the edge a legacy
    /// style gives data points, of a wireframe over the theme's thinnest line in the band's color; null for none.
    /// </summary>
    Outline? BandLine(ChartGroup group, int index, int bands)
    {
        var own = BandLook(group, index)?.Element(Ns.A + "ln") ?? group.Series.FirstOrDefault()?.SpPr?.Element(Ns.A + "ln");
        var wireframe = Wired(group);
        if (legacy == null && own == null)
            return wireframe ? new Outline(9525, new SolidFill(AutoColor(index)), "solid", "flat", "round", 8, "sng") : null;
        List<(XElement Line, ColorContext Colors)> layers = legacy == null ? [] : wireframe ? [ThemeLine(Rgb(LegacyColor(index, bands + 1)))] : LegacyEdge(LegacyColor(index, bands + 1));
        if (own != null)
            layers.Add((own, colors));
        return layers.Count > 0 && OutlineReader.Merge(layers) is { Visible: true } line ? line : null;
    }

    /// <summary>Clips a polygon with values at its corners to where the (linearly interpolated) value is above or below a level.</summary>
    static List<(double X, double Y, double V)> Clip(List<(double X, double Y, double V)> polygon, double level, bool above)
    {
        var result = new List<(double X, double Y, double V)>();
        for (var i = 0; i < polygon.Count; i++)
        {
            var current = polygon[i];
            var next = polygon[(i + 1) % polygon.Count];
            var currentIn = above ? current.V >= level : current.V <= level;
            var nextIn = above ? next.V >= level : next.V <= level;
            if (currentIn)
                result.Add(current);
            if (currentIn != nextIn && next.V != current.V)
            {
                var f = (level - current.V) / (next.V - current.V);
                result.Add((current.X + f * (next.X - current.X), current.Y + f * (next.Y - current.Y), level));
            }
        }
        return result;
    }

    // ---------------------------------------------------------------- radar

    /// <summary>
    /// Radar charts (catalog: chart.radar): one spoke per category clockwise from 12 o'clock, the value gridlines as
    /// polygons, the value axis line as all spokes and its labels along the first one (the category axis line and
    /// gridlines are not drawn). The radar is centered in the plot area; its radius leaves room for the category
    /// labels, measured: the widest label plus 0.3056 s − 3.005 pt on either side and a line plus 0.3127 s − 5.248 pt
    /// above and below (s = label size), whatever the labels' positions.
    /// </summary>
    string Radar(List<ChartGroup> groups, Box outer) =>
        Net(groups, outer) is { } net ? net.Ground + net.Lines + (Classic ? net.Frame : "") + net.Series(groups) + net.Axis : "";

    /// <summary>What a net is drawn of: the ground of the plot area and its outline, the lines of its grid, its series, and its axis with the numbers and the names.</summary>
    sealed record NetParts(string Ground, string Lines, string Frame, Func<IReadOnlyList<ChartGroup>, string> Series, string Axis);

    NetParts? Net(List<ChartGroup> groups, Box outer)
    {
        var first = groups[0];
        var valueAxis = model.Axes.FirstOrDefault(a => a.IsValue && first.AxisIds.Contains(a.Id));
        var categoryAxis = model.Axes.FirstOrDefault(a => !a.IsValue && first.AxisIds.Contains(a.Id));
        var all = groups.SelectMany(g => g.Series).ToList();
        var n = all.Count == 0 ? 0 : all.Max(s => Math.Max(s.Values.Count, s.Categories.Count));
        if (valueAxis == null || n == 0)
            return null;
        var labels = NamesAround(categoryAxis, all.Find(s => s.Categories.Count > 0), n);
        var categoryStyle = Style(categoryAxis?.TxPr, "categoryAxis");
        if (slide.Presentation.Excel)
            categoryStyle = categoryStyle with { Kerning = false };
        var value = new AxisLayout { Axis = valueAxis, Groups = groups, Style = Style(valueAxis.TxPr, "valueAxis") };
        var showCategories = categoryAxis is { Deleted: false, TickLabelPosition: not "none" };

        double cx, cy, radius, side;
        List<List<string>>? wrapped = null;
        var (inner, room) = PlacedNet(showCategories ? labels : [], categoryStyle, value);
        if (inner is { } manual)
        {
            (cx, cy, radius) = (manual.X + manual.W / 2, manual.Y + manual.H / 2, Math.Max(1, Math.Min(manual.W, manual.H) / 2));
            side = Math.Min(manual.W, manual.H);
        }
        else
        {
            outer = room ?? outer;
            (cx, cy) = (outer.X + outer.W / 2, outer.Y + outer.H / 2);
            // Value labels centered on the outermost polygon reach half a line minus 6 pt past an automatic plot area.
            radius = Math.Max(1, Math.Min(outer.W / 2, outer.H / 2 - Math.Max(0, value.HasLabels && room == null ? LineHeight(value.Style) / 2 - 6 : 0)));
            side = Math.Min(outer.W, outer.H) + 2 * EdgeGap;
            if (showCategories)
                (wrapped, radius) = NetNames(labels, categoryStyle, outer);
        }
        // A radar divides half the plot area with its names and 6 pt by lines of ten ninths (measured with Excel's
        // Axis.MajorUnit at 221 heights for letters of 8, 10, 12 and 18 pt: all; PowerPoint steps a radius of 109 pt with 18 pt
        // labels by 2 up to 10, Word one of 82 pt with 9 pt labels by 5 up to 35), and two thirds of a line are left of each
        // interval where wide names make the net small (measured: seven of 8.2 pt, but not of 7.9). A net placed by hand without its names is
        // divided by its own size (measured on 73 sizes).
        var steps = Math.Clamp((int)Math.Floor(Math.Min(side * 0.45, PlotLayout() == null ? radius / 0.66 : double.PositiveInfinity) / LineStep(value.Style)), 1, 10);
        ScaleValueAxis(value, radius, interval: radius / (steps + 0.5));
        (value.Start, value.End) = valueAxis.Reversed ? (radius, 0.0) : (0.0, radius);
        var direction = categoryAxis?.Reversed == true ? -1 : 1;
        var square = new Box(cx - radius, cy - radius, 2 * radius, 2 * radius);
        double Angle(int i) => direction * 2 * Math.PI * i / n;
        (double X, double Y) At(int i, double r) => (cx + r * Math.Sin(Angle(i)), cy - r * Math.Cos(Angle(i)));
        // Values below the least one lie on the other side of the middle, those above the largest beyond the net (measured: xlsx/print/c-beyond).
        double Radius(double v) => value.Map(v);
        bool Beyond(ChartSeries series) => series.Values.Exists(v => v is { } number && !value.Holds(number));
        // A label's middle lies a fifth of the net's radius further out than its point, whatever the size of its letters or of the
        // marker (measured in Excel and PowerPoint: xlsx/print/c-radarlabels).
        void Labelled(ChartGroup group, ChartSeries series, IReadOnlyList<(double X, double Y)?> points)
        {
            for (var i = 0; i < points.Count; i++)
            {
                if (points[i] is { } p && series.Values.ElementAtOrDefault(i) is { } raw && DataLabel(group, series, i) is { } spec)
                    LabelAtPoint(spec, LabelText(spec, series, i, raw, 0), p.X + 0.2 * radius * Math.Sin(Angle(i)), p.Y - 0.2 * radius * Math.Cos(Angle(i)), "ctr", point: p);
            }
        }

        var svg = new StringBuilder();
        string Ground(bool filled, bool lined) => Area(model.PlotArea?.Element(Ns.C + "spPr"), new Box(cx - radius, cy - radius, 2 * radius, 2 * radius), snap: false, defaultFill: Classic && legacy != null ? LegacyPlotArea() : null, filled: filled, lined: lined);
        // With its names a net is told to begin where it does without them, as large as its room (measured in Excel).
        var whole = Math.Min(outer.W, outer.H) + (room != null ? 2 * EdgeGap : 0);
        var ground = Mark(ChartPartKind.PlotArea, Ground(true, !Classic) + Body(new Box(square.X, square.Y, whole, whole)), square);
        foreach (var (element, minor) in new[] { (valueAxis.MinorGridlines, true), (valueAxis.MajorGridlines, false) })
        {
            if (element == null)
                continue;
            var outline = GridOutline(element);
            foreach (var tick in minor ? value.Scale.MinorTicks() : value.Scale.Ticks())
            {
                var r = value.Map(tick);
                if (r > 0.01)
                    svg.Append(Mark(Lines(minor), Polyline(Enumerable.Range(0, n).Select(i => At(i, r)).ToList(), outline, closed: true), valueAxis.Id));
            }
        }
        var (grid, frame) = (svg.ToString(), Ground(false, true));
        svg.Clear();

        string Drawn(IReadOnlyList<ChartGroup> some) => Shadowed(() =>
        {
            var drawn = new StringBuilder();
            foreach (var group in some)
            {
                foreach (var series in group.Series)
                {
                    var outline = SeriesOutline(group, series);
                    var from = drawn.Length;
                    if (group.IsFilledRadar)
                    {
                        // Filled radars draw blank values at the center.
                        var corners = Enumerable.Range(0, n).Select(i => At(i, Radius(series.Values.ElementAtOrDefault(i) ?? value.Scale.Min))).ToList();
                        var d = new StringBuilder();
                        for (var i = 0; i < corners.Count; i++)
                            d.Append(i == 0 ? 'M' : 'L').Append(Px(corners[i].X)).Append(' ').Append(Px(corners[i].Y));
                        drawn.Append(ShapePart(series, -1, Around(Bounds(corners)), PointFill(group, series, -1), outline, (f, o) => $"<path d=\"{d}Z\"{FillOver(f, Bounds(corners))}{StrokeOver(o, Bounds(corners))}/>"));
                        if (Beyond(series))
                            CutFrom(drawn, from, square);
                        drawn.Append(Spots(series, [.. corners]));
                        Labelled(group, series, [.. corners]);
                        continue;
                    }
                    var points = Enumerable.Range(0, n).Select(i => series.Values.ElementAtOrDefault(i) is { } v ? At(i, Radius(v)) : ((double X, double Y)?)null).ToList();
                    if (outline is { Visible: true })
                    {
                        // Lines stop at blank values; the last point connects to the first. Where the colors vary, a piece has that of the point it leads to.
                        var line = Varied(group)
                            ? string.Concat(Enumerable.Range(1, points.Count).Where(i => points[i - 1].HasValue && points[i % points.Count].HasValue)
                                .Select(i => Polyline([points[i - 1]!.Value, points[i % points.Count]!.Value], SeriesOutline(group, series, i % points.Count)!, closed: false)))
                            : points.All(p => p.HasValue)
                            ? Polyline(points.Select(p => p!.Value).ToList(), outline, closed: true)
                            : string.Concat(Runs(points.Append(points[0]).ToList()).Select(run => Polyline(run, outline, closed: false)));
                        drawn.Append(LineGlow(series, line, Around(Bounds(points.Where(p => p.HasValue).Select(p => p!.Value))), null)).Append(line);
                        if (Beyond(series))
                            CutFrom(drawn, from, square);
                    }
                    if (Marker(group, series) is { } marker)
                    {
                        drawn.Append(Together(() => string.Concat(Enumerable.Range(0, points.Count)
                            .Where(i => points[i].HasValue && series.Values[i] <= value.Scale.Max + 1e-9 * Math.Abs(value.Scale.Max))
                            .Select(i => (Index: i, At: points[i]!.Value))
                            .Select(p => ShapePart(series, p.Index, MarkerRoom(marker, p.At, outline), Varied(group)
                                ? DrawMarker(marker, p.Index, p.At.X, p.At.Y, PointFill(group, series, p.Index), outline, edge: AutoPointColor(group, series, p.Index))
                                : DrawMarker(marker, series.Index, p.At.X, p.At.Y, PointFill(group, series, p.Index), outline), marker: true))), markers: true));
                    }
                    drawn.Append(Spots(series, points));
                    Labelled(group, series, points);
                }
            }
            return drawn.ToString();
        });

        if (!valueAxis.Deleted && AxisOutline(valueAxis) is { Visible: true } spokes)
        {
            // Charts without style part draw spokes only where the axis has a line of its own or the category axis has major
            // gridlines; these draw them in the value axis' line, not in their own (measured, local/radarspk-*).
            if (legacy == null || valueAxis.SpPr?.Element(Ns.A + "ln") != null || categoryAxis?.MajorGridlines != null)
                for (var i = 0; i < n; i++)
                    svg.Append(Mark(ChartPartKind.Axis, Polyline([(cx, cy), At(i, radius)], spokes, closed: false), valueAxis.Id));
            // The marks of the axis stand on every spoke, to its left as seen from the middle where they lead outwards, but none
            // where gridlines of their kind run through them (measured in all three programs: xlsx/print/c-radarlabels).
            foreach (var minor in new[] { false, true })
            {
                var kind = minor ? valueAxis.MinorTickMark : valueAxis.MajorTickMark;
                if (kind is not ("in" or "out" or "cross") || (minor ? valueAxis.MinorGridlines : valueAxis.MajorGridlines) != null)
                    continue;
                var (length, unit) = (Tick(value.Style, minor), 1 / radius);
                foreach (var r in Marks(value, minor).Where(r => r > 0.01))
                    for (var i = 0; i < n; i++)
                    {
                        var ((x, y), (outX, outY)) = (At(i, r), At(i, radius));
                        var (left, right) = (kind == "in" ? 0 : length * unit, kind == "out" ? 0 : length * unit);
                        svg.Append(Polyline([(x + (outY - cy) * left, y - (outX - cx) * left), (x - (outY - cy) * right, y + (outX - cx) * right)], spokes, closed: false));
                    }
            }
        }

        // Value labels right-aligned left of the first spoke (measured gap: 1.14 s − 1.25 pt), centered on the ticks.
        if (value.HasLabels)
        {
            var style = value.Style;
            var gap = 1.14 * style.Size - 1.25;
            var ticks = value.Scale.Ticks().ToList();
            for (var i = 0; i < ticks.Count && i < value.Labels.Count; i++)
            {
                var label = value.Labels[i];
                var (x, y) = At(0, value.Map(ticks[i]));
                svg.Append(Mark(ChartPartKind.Axis, Written(label, style, x - gap - Width(label, style), MiddleBaseline(style, y)), valueAxis.Id));
            }
        }

        if (showCategories)
        {
            wrapped ??= [.. labels.Select(l => new List<string> { l })];
            for (var i = 0; i < n; i++)
                svg.Append(Mark(ChartPartKind.RadarLabels, NetName(wrapped[i], categoryStyle, At(i, radius * NetReach), Math.Sin(Angle(i)), Math.Cos(Angle(i))), PlaceOf(first)));
        }
        return new NetParts(ground, grid, frame, Drawn, svg.ToString());
    }

    /// <summary>A polyline (or polygon) with its vertices on the pixel grid like PowerPoint's chart lines.</summary>
    string Polyline(List<(double X, double Y)> points, Outline outline, bool closed)
    {
        if (points.Count < 2 || outline is not { Visible: true })
            return "";
        var d = new StringBuilder();
        for (var i = 0; i < points.Count; i++)
        {
            var p = SnapPoint(points[i], outline);
            d.Append(i == 0 ? 'M' : 'L').Append(Px(p.X)).Append(' ').Append(Px(p.Y));
        }
        if (closed)
            d.Append('Z');
        return $"<path d=\"{d}\" fill=\"none\"{StrokeOver(outline, Bounds(points))}/>";
    }

    // ---------------------------------------------------------------- pie and doughnut

    /// <summary>The plot area of a pie or a ring: the square around it with its slices drawn out, as Excel fills and outlines it.</summary>
    Box? roundPlot;

    string Pie(ChartGroup group, Box plot)
    {
        if (group.Type == "ofPieChart")
            return OfPie(group, plot);
        var svg = new StringBuilder();
        var doughnut = group.Type == "doughnutChart";
        var rings = doughnut ? group.Series : group.Series.Take(1).ToList();
        if (rings.Count == 0)
            return "";
        var maxExplosion = rings.SelectMany(s => s.Points.Values.Select(p => ChartModel.Number(p, "explosion") ?? 0)
            .Append(ChartModel.Number(s.Element, "explosion") ?? 0)).DefaultIfEmpty(0).Max() / 100;
        // With data labels that may go outside (outEnd, bestFit) PowerPoint keeps a margin around the pie for them;
        // inside labels (inEnd, ctr) and doughnut labels leave it its full size (measured with local/pielabels). The
        // series' labels decide, not single points' (measured: centered labels with some at bestFit, LibreOffice's
        // tdf125444 and percentage-number-formats).
        var outward = rings.Select(r => DataLabel(group, r, -1))
            .Any(l => l != null && (doughnut || (l.Position ?? "bestFit") is "bestFit" or "outEnd"));
        // Such a pie is 7/8 of half the plot's smaller side less 1.375 pt, however large its labels are (measured in Excel with
        // letters of 8 to 24 pt in charts of five sizes, xlsx/print/c-pielabels; the same in Word's PDFs: LibreOffice's
        // extras-layout/tdf137116 53.71 pt of 63.0, outside_long_data_label 59.0 of 69.0, tdf134866 99.25 of 115).
        var half = Math.Min(plot.W, plot.H) / 2;
        // Word keeps the margin where a series has data labels at all, even labels that show nothing (measured with
        // docx/local probes of LibreOffice's extras-ooxmlexport/tdf123873, scratch/WordProbes/probe_pielabels.py: its pie
        // 64.7 pt in radius with series c:dLbls of every show* 0, the flags alone or with text properties, a separator
        // or point entries, as with values shown, 75.5 pt without c:dLbls; probe_charttitle.py ct-nodl: fdo78474's
        // pie 32.6 pt with its c:dLbls of flags, 38.85 pt without).
        outward |= slide.Presentation.Word && rings.Select(r => r.Element.Element(Ns.C + "dLbls"))
            .Any(l => l != null && !model.Says(l, "delete", missing: false)
                      && (doughnut || (ChartModel.Val(l, "dLblPos") ?? "bestFit") is "bestFit" or "outEnd"));
        var available = outward && PlotLayout() == null ? PieLabelShare * half - PieLabelMargin : half;
        // A plot area placed by hand around the pie itself (layoutTarget inner) holds the pie with its series' explosion,
        // single exploded slices reach beyond it (measured: LibreOffice's tdf146756_bestFit, one slice exploded by 17 %,
        // and tdf146487, all by 8 %).
        var seriesExplosion = rings.Select(s => ChartModel.Number(s.Element, "explosion") ?? 0).DefaultIfEmpty(0).Max() / 100;
        var radius = Math.Max(1, available) / (1 + (PlotLayout() is { Inner: true } ? seriesExplosion : maxExplosion));
        var (cx, cy) = (plot.X + plot.W / 2, plot.Y + plot.H / 2);
        var reach = radius * (1 + maxExplosion);
        roundPlot = new Box(cx - reach, cy - reach, 2 * reach, 2 * reach);
        // One that does not say how large its hole is has none (measured in Excel: xlsx/print/c-leftout).
        var hole = doughnut && group.HoleSize > 0 ? Math.Clamp(group.HoleSize, 10, 90) / 100 : 0;
        var ringWidth = (radius - radius * hole) / rings.Count;

        for (var ring = 0; ring < rings.Count; ring++)
        {
            var series = rings[ring];
            // The first series is the innermost ring.
            var outer = radius - (rings.Count - 1 - ring) * ringWidth;
            var inner = doughnut ? outer - ringWidth : 0;
            var total = series.Values.Sum(v => Math.Abs(v ?? 0));
            if (total <= 0)
                continue;
            var angle = group.FirstSliceAngle;
            var together = ChartModel.Number(series.Element, "explosion") ?? 0;
            var beside = new List<PieText>();
            for (var i = 0; i < series.Values.Count; i++)
            {
                // A value of zero has a label, too, on the ray between its neighbors, an empty one has none (measured in Excel).
                if (series.Values[i] is not { } value)
                    continue;
                var sweep = Math.Abs(value) / total * 360;
                if (group.Backwards)
                    angle -= sweep;
                var explosion = (series.Points.TryGetValue(i, out var dPt) ? ChartModel.Number(dPt, "explosion") : null) ?? together;
                var mid = (angle + sweep / 2) * Math.PI / 180;
                var (ox, oy) = (Math.Sin(mid) * outer * explosion / 100, -Math.Cos(mid) * outer * explosion / 100);
                if (sweep > 0)
                    svg.Append(ShapePart(series, i, Around(SliceBounds(cx + ox, cy + oy, outer, inner, angle, sweep)), PointFill(group, series, i), PointOutline(series, i), (f, o) => SlicePath(f, o, cx + ox, cy + oy, outer, inner, angle, sweep)))
                        .Append(SliceSpot(series, i, doughnut ? cx : cx + ox, doughnut ? cy : cy + oy, outer, inner, angle, sweep));
                if (DataLabel(group, series, i) is { } spec)
                {
                    if (doughnut)
                    {
                        // Doughnut labels sit in the middle of the ring.
                        var label = LabelText(spec, series, i, value, total);
                        var (w, h) = LabelSize(spec, label);
                        var (dx, dy) = (Math.Sin(mid), -Math.Cos(mid));
                        var (x, y) = (cx + ox + dx * (outer + inner) / 2, cy + oy + dy * (outer + inner) / 2);
                        var placed = Moved(spec, new Box(x - w / 2, y - h / 2, w, h));
                        var start = dataLabels.Length;
                        LeaderTo(spec, placed, [(x, y)], RingPart(cx + ox, cy + oy, outer, inner, angle, sweep));
                        DrawLabel(spec, label, placed.X, placed.Y, start, (x, y));
                    }
                    else
                        PieLabel(spec, series, i, value, total, FlatSlice(cx + ox, cy + oy, outer, angle, sweep), beside);
                }
                if (!group.Backwards)
                    angle += sweep;
            }
            DrawBeside(beside);
        }
        if (!doughnut)
            svg.Append(UnseenSlices(group, (series, i, angle, sweep) => SliceSpot(series, i, cx, cy, radius, 0, angle, sweep)));
        return svg.ToString();
    }

    /// <summary>The points a pie of pie or a bar of pie puts into its second plot.</summary>
    static HashSet<int> SecondPlot(ChartGroup group, List<double> values)
    {
        var (n, total) = (values.Count, values.Sum());
        var splitPos = ChartModel.Number(group.Element, "splitPos");
        var second = new HashSet<int>();
        switch (ChartModel.Val(group.Element, "splitType") ?? "auto")
        {
            case "cust":
                foreach (var point in group.Element.Element(Ns.C + "custSplit")?.Elements(Ns.C + "secondPiePt") ?? [])
                {
                    if (int.TryParse(point.Attribute("val")?.Value, out var index) && index >= 0 && index < n)
                        second.Add(index);
                }
                break;
            case "val":
                for (var i = 0; i < n; i++)
                    if (values[i] < (splitPos ?? 0)) second.Add(i);
                break;
            case "percent":
                for (var i = 0; i < n; i++)
                    if (total > 0 && values[i] / total * 100 < (splitPos ?? 0)) second.Add(i);
                break;
            default:
                var count = (int)Math.Clamp(splitPos ?? 2, 0, n);
                for (var i = n - count; i < n; i++)
                    second.Add(i);
                break;
        }
        return second;
    }

    /// <summary>
    /// Pie of pie and bar of pie (c:ofPieChart, catalog: chart.pie): the points the split puts aside (splitType pos:
    /// the last splitPos, 2 by default; val and percent: those below splitPos; cust: c:secondPiePt) are drawn as a second
    /// pie or a stacked bar beside the main pie, which shows them as one slice (formatted by the extra data point)
    /// centered towards it; the second plot is secondPieSize % of the main pie high, a bar half as wide as high, the gap
    /// between them gapWidth % of a constant share of the main pie, the second pie's slices start (clockwise) where the
    /// combined slice ends, the bar's first point on top; series lines join them (measured with generated/charts-details).
    /// </summary>
    string OfPie(ChartGroup group, Box plot)
    {
        var svg = new StringBuilder();
        if (group.Series.FirstOrDefault() is not { } series)
            return "";
        var values = series.Values.Select(v => Math.Abs(v ?? 0)).ToList();
        var n = values.Count;
        var bar = (group.Element.Element(Ns.C + "ofPieType")?.Attribute("val")?.Value ?? "pie") == "bar";
        var (total, second) = (values.Sum(), SecondPlot(group, values));
        var other = second.Sum(i => values[i]);
        if (total <= 0)
            return "";

        // Sizes relative to the main pie's diameter, fitted to the plot area and centered.
        var size = Math.Clamp(ChartModel.Number(group.Element, "secondPieSize") ?? 75, 5, 200) / 100;
        var gapWidth = (ChartModel.Number(group.Element, "gapWidth") ?? 100) / 100;
        // The gap is half as wide as the second plot would be at 100 % (measured in Excel, where slices tell their places, on 50 charts); a bar higher than the
        // main pie makes both smaller, a second pie does not.
        var (secondWidth, gap) = bar ? (size / 2, 0.25 * gapWidth) : (size, 0.5 * gapWidth);
        var diameter = Math.Max(1, Math.Min(plot.W / (1 + gap + secondWidth), plot.H / (bar ? Math.Max(1, size) : 1)));
        // With labels that may go outside, the main pie keeps the margin a pie keeps for them (see Pie; measured in Word's PDF of a
        // bar of pie with percentages at bestFit: its pie 169.9 pt across where the plot gives 198).
        var seriesLabel = DataLabel(group, series, -1);
        if (seriesLabel != null && (seriesLabel.Position ?? "bestFit") is "bestFit" or "outEnd" && PlotLayout() == null)
            diameter = Math.Max(1, 2 * (PieLabelShare * diameter / 2 - PieLabelMargin));
        var left = plot.X + (plot.W - diameter * (1 + gap + secondWidth)) / 2;
        var cy = plot.Y + plot.H / 2;
        var (cx, r) = (left + diameter / 2, diameter / 2);

        // The main pie: the combined slice centered towards the second plot (90°, clockwise from the top). One that goes against the
        // clock begins at the upper edge of that slice, its second pie at the top and its bar at the foot (measured in LibreOffice).
        var back = group.Backwards;
        var otherSweep = other / total * 360;
        var angle = back ? 90 - otherSweep / 2 : 90 + otherSweep / 2;
        var beside = new List<PieText>();
        for (var i = 0; i < n; i++)
        {
            if (second.Contains(i) || series.Values[i] == null)
                continue;
            var sweep = values[i] / total * 360;
            if (back)
                angle -= sweep;
            if (sweep > 0)
                svg.Append(ShapePart(series, i, Around(SliceBounds(cx, cy, r, 0, angle, sweep)), PointFill(group, series, i), PointOutline(series, i), (f, o) => SlicePath(f, o, cx, cy, r, 0, angle, sweep)));
            // Its label as a pie's (see PieLabel).
            if (DataLabel(group, series, i) is { } spec)
                PieLabel(spec, series, i, values[i], total, FlatSlice(cx, cy, r, angle, sweep), beside);
            if (!back)
                angle += sweep;
        }
        if (other > 0)
        {
            svg.Append(ShapePart(series, n, Around(SliceBounds(cx, cy, r, 0, 90 - otherSweep / 2, otherSweep)), PointFill(group, series, n), PointOutline(series, n), (f, o) => SlicePath(f, o, cx, cy, r, 0, 90 - otherSweep / 2, otherSweep)));
            // The combined slice's label: the points it stands for together (Word's 18 % for 8, 6 and 4 %).
            if ((DataLabel(group, series, n) ?? seriesLabel) is { } combined)
                PieLabel(combined, series, n, other, total, FlatSlice(cx, cy, r, 90 - otherSweep / 2, otherSweep), beside);
        }
        DrawBeside(beside);

        // The second plot.
        var secondLeft = left + diameter * (1 + gap);
        var height = size * diameter;
        (double X, double Y) top, bottom;
        if (bar)
        {
            var w = secondWidth * diameter;
            var y = cy - height / 2;
            foreach (var i in second.OrderBy(i => back ? -i : i))
            {
                var h = other > 0 ? values[i] / other * height : 0;
                if (h > 0)
                    svg.Append(ShapePart(series, i, new Box(secondLeft, y, w, h), PointFill(group, series, i), PointOutline(series, i), (f, o) => Bar(new Box(secondLeft, y, w, h), f, o)));
                // Its label right of the bar beside its middle, its text 6 pt off the bar (measured in Word's PDF: 6.08 pt).
                if (series.Values[i] != null && DataLabel(group, series, i) is { } spec)
                {
                    var text = LabelText(spec, series, i, values[i], total);
                    var (lw, lh) = LabelSize(spec, text);
                    var placed = Moved(spec, new Box(secondLeft + w + 6.08 - spec.Insets.L, y + h / 2 - lh / 2, lw, lh));
                    var start = dataLabels.Length;
                    var (corners, middles) = Frame(new Box(secondLeft, y, w, h));
                    LeaderTo(spec, placed, middles, corners);
                    DrawLabel(spec, text, placed.X, placed.Y, start, (secondLeft + w, y + h / 2));
                }
                y += h;
            }
            (top, bottom) = ((secondLeft, cy - height / 2), (secondLeft, cy + height / 2));
        }
        else
        {
            var (cx2, r2) = (secondLeft + height / 2, height / 2);
            var a = back ? 0 : 90 + otherSweep / 2;
            var besideSecond = new List<PieText>();
            foreach (var i in second.OrderBy(i => i))
            {
                var sweep = other > 0 ? values[i] / other * 360 : 0;
                if (back)
                    a -= sweep;
                if (sweep > 0)
                    svg.Append(ShapePart(series, i, Around(SliceBounds(cx2, cy, r2, 0, a, sweep)), PointFill(group, series, i), PointOutline(series, i), (f, o) => SlicePath(f, o, cx2, cy, r2, 0, a, sweep)));
                if (series.Values[i] != null && DataLabel(group, series, i) is { } spec)
                    PieLabel(spec, series, i, values[i], total, FlatSlice(cx2, cy, r2, a, sweep), besideSecond);
                if (!back)
                    a += sweep;
            }
            DrawBeside(besideSecond);
            (top, bottom) = ((cx2, cy - r2), (cx2, cy + r2));
        }

        svg.Append(OfPieSpots(group, (cx, cy, r), (secondLeft, height, bar)));

        // Series lines from the combined slice's edges to the second plot's top and bottom.
        if (other > 0 && group.Element.Element(Ns.C + "serLines") is { } lines)
        {
            var outline = lines.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") is { } ln
                ? OutlineReader.Merge([(ln, colors)])
                : new Outline(9525, new SolidFill(RgbColor.Black), "solid", "flat", "round", 8, "sng");
            if (outline is { Visible: true })
            {
                (double X, double Y) Edge(double degrees) => (cx + Math.Sin(degrees * Math.PI / 180) * r, cy - Math.Cos(degrees * Math.PI / 180) * r);
                var (e0, e1) = (Edge(90 - otherSweep / 2), Edge(90 + otherSweep / 2));
                svg.Append(Mark(ChartPartKind.SeriesLines, $"<path d=\"M{Px(e0.X)} {Px(e0.Y)}L{Px(top.X)} {Px(top.Y)}M{Px(e1.X)} {Px(e1.Y)}L{Px(bottom.X)} {Px(bottom.Y)}\" fill=\"none\"{paint.Stroke(outline, 0, 0, defs)}/>", PlaceOf(group)));
            }
        }
        return svg.ToString();
    }

    static string Slice(double cx, double cy, double r, double inner, double start, double sweep)
    {
        (double X, double Y) Point(double radius, double degrees)
        {
            var a = degrees * Math.PI / 180;
            return (cx + Math.Sin(a) * radius, cy - Math.Cos(a) * radius);
        }
        if (sweep >= 359.999)
        {
            var ring = $"M{Px(cx - r)} {Px(cy)}a{Px(r)} {Px(r)} 0 1 0 {Px(2 * r)} 0a{Px(r)} {Px(r)} 0 1 0 {Px(-2 * r)} 0Z";
            return inner > 0 ? ring + $"M{Px(cx - inner)} {Px(cy)}a{Px(inner)} {Px(inner)} 0 1 1 {Px(2 * inner)} 0a{Px(inner)} {Px(inner)} 0 1 1 {Px(-2 * inner)} 0Z" : ring;
        }
        var large = sweep > 180 ? 1 : 0;
        var a0 = Point(r, start);
        var a1 = Point(r, start + sweep);
        if (inner <= 0)
            return $"M{Px(cx)} {Px(cy)}L{Px(a0.X)} {Px(a0.Y)}A{Px(r)} {Px(r)} 0 {large} 1 {Px(a1.X)} {Px(a1.Y)}Z";
        var b1 = Point(inner, start + sweep);
        var b0 = Point(inner, start);
        return $"M{Px(a0.X)} {Px(a0.Y)}A{Px(r)} {Px(r)} 0 {large} 1 {Px(a1.X)} {Px(a1.Y)}L{Px(b1.X)} {Px(b1.Y)}A{Px(inner)} {Px(inner)} 0 {large} 0 {Px(b0.X)} {Px(b0.Y)}Z";
    }
}
