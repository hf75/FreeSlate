using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx.Charts;

/// <summary>Remarks a series none of whose cells shows, as an annotation: it is no part of the picture, though the file has it.</summary>
sealed class Unseen;

/// <summary>One data series (c:ser) with its cached values (ECMA-376 Part 1, §21.2.2).</summary>
public sealed class ChartSeries
{
    public required XElement Element { get; init; }
    public int Index { get; init; }
    /// <summary>Its name, or the one Office gives a series without: "Series1".</summary>
    public string Name { get; set; } = "";

    /// <summary>Whether it has a name of its own.</summary>
    public bool IsNamed { get; init; }
    public List<string> Categories { get; init; } = [];

    /// <summary>The numbers of categories that are some, days as a rule, to be shown in the format of the axis; empty for texts.</summary>
    public List<double?> CategoryNumbers { get; init; } = [];

    /// <summary>The formats of single categories that have others than <see cref="CategoryFormatCode"/>, by their index.</summary>
    internal Dictionary<int, string> CategoryFormats { get; init; } = [];
    public List<double?> Values { get; init; } = [];
    public List<double?> XValues { get; init; } = [];

    /// <summary>The bubble sizes of a bubble chart series (c:bubbleSize).</summary>
    public List<double?> BubbleSizes { get; init; } = [];

    public string FormatCode { get; init; } = "General";
    public string CategoryFormatCode { get; init; } = "General";

    /// <summary>The formats of single values that have others than <see cref="FormatCode"/>, by the index of their point.</summary>
    internal Dictionary<int, string> ValueFormats { get; init; } = [];

    /// <summary>The number format of a value: its own, as its cell has it, or that of the series.</summary>
    internal string FormatAt(int point) => ValueFormats.GetValueOrDefault(point) ?? FormatCode;

    /// <summary>The format of the first size of a bubble, and those of single ones that have others.</summary>
    internal (string Code, Dictionary<int, string> Own) SizeFormats { get; init; } = ("General", []);

    internal string SizeFormatAt(int point) => SizeFormats.Own.GetValueOrDefault(point) ?? SizeFormats.Code;

    /// <summary>
    /// The outer levels of multi-level categories (c:multiLvlStrCache), innermost first after
    /// <see cref="Categories"/>: a level names a group at its first category and holds null for the others.
    /// </summary>
    public List<List<string?>> OuterCategories { get; init; } = [];

    public XElement? SpPr => Element.Element(Ns.C + "spPr");

    /// <summary>Data point overrides (c:dPt) by point index.</summary>
    public Dictionary<int, XElement> Points { get; init; } = [];

    /// <summary>Its categories and values as the chart lists them, with the formats of the values, where an axis of dates has spread them over its days; else null.</summary>
    internal (List<string> Names, List<double?> Values, Dictionary<int, string> Formats)? Listed { get; set; }

    /// <summary>
    /// The categories of a date axis no date falls on: no data points, unlike blank cells (lines and areas run on
    /// through them; measured: PowerPoint joins 5 and 12 January on a day axis with dispBlanksAs gap).
    /// </summary>
    public HashSet<int> Fillers { get; } = [];

    (XElement? All, Dictionary<int, XElement> Own)? labels;
    Dictionary<string, string?>? labelTexts;

    /// <summary>The labels of the series (c:dLbls) and those of its points by their index, looked up once: a series may hold thousands of points.</summary>
    public (XElement? All, Dictionary<int, XElement> Own) Labels
    {
        get
        {
            if (labels is not { } known)
            {
                known = (Element.Element(Ns.C + "dLbls"), []);
                foreach (var label in known.All?.Elements(Ns.C + "dLbl") ?? [])
                {
                    if (label.Element(Ns.C + "idx").Int("val") is { } index)
                        known.Own.TryAdd(index, label);
                }
                labels = known;
            }
            return known;
        }
    }

    /// <summary>The texts of cells that stand in the labels (c15:dlblRangeCache), by the index of their point.</summary>
    public Dictionary<string, string?> LabelTexts
    {
        get
        {
            if (labelTexts == null)
            {
                labelTexts = [];
                foreach (var pt in Element.Element(Ns.C + "extLst")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "dlblRangeCache")?.Elements(Ns.C + "pt") ?? [])
                    labelTexts.TryAdd(pt.Attribute("idx")?.Value ?? "", pt.Element(Ns.C + "v")?.Value);
            }
            return labelTexts;
        }
    }
}

/// <summary>A chart type group of the plot area (c:barChart, c:lineChart, c:pieChart …) and its series.</summary>
public sealed class ChartGroup
{
    public required XElement Element { get; init; }

    /// <summary>The element's local name, e.g. "barChart".</summary>
    public string Type => Element.Name.LocalName;

    /// <summary>The unit a date axis counts in (days, months, years), null without one.</summary>
    public string? TimeUnit { get; set; }

    /// <summary>The place of a date on that axis, from 0; null without one.</summary>
    public Func<double, int>? DatePlace { get; set; }

    public bool IsBar => Type is "barChart" or "bar3DChart";
    public bool IsLine => Type is "lineChart" or "line3DChart" or "stockChart";
    public bool IsArea => Type is "areaChart" or "area3DChart";
    public bool IsPie => Type is "pieChart" or "pie3DChart" or "doughnutChart" or "ofPieChart";
    public bool IsScatter => Type is "scatterChart" or "bubbleChart";
    public bool IsBubble => Type == "bubbleChart";
    public bool IsSurface => Type is "surfaceChart" or "surface3DChart";
    public bool IsRadar => Type == "radarChart";

    /// <summary>
    /// The format of the first number that stands along an axis of values: of points these are the ones across on their first axis and the ones up on the other (measured in Excel);
    /// null for a group without series.
    /// </summary>
    internal string? FormatAlong(ChartAxis axis) => Series.Count == 0 ? null
        : IsScatter && AxisIds.Count > 0 && AxisIds[0] == axis.Id ? Series[0].CategoryFormats.GetValueOrDefault(0) ?? Series[0].CategoryFormatCode : Series[0].FormatAt(0);

    /// <summary>Which of the kinds lies beneath which.</summary>
    internal int Layer => IsPie ? 0 : IsArea || IsFilledRadar ? 1 : IsBar ? 2 : IsRadar ? 4 : IsScatter ? 5 : 3;

    /// <summary>A radar chart of filled polygons (c:radarStyle val="filled").</summary>
    public bool IsFilledRadar => IsRadar && ChartModel.Val(Element, "radarStyle") == "filled";

    /// <summary>Series drawn as lines with line keys in the legend: line (not 3D ribbons), stock, scatter and unfilled radar charts.</summary>
    public bool HasLines => IsLine && Type != "line3DChart" || IsScatter && !IsBubble || IsRadar && !IsFilledRadar;

    /// <summary>Bars grow horizontally (c:barDir val="bar").</summary>
    public bool Horizontal { get; init; }

    /// <summary>clustered, stacked, percentStacked or standard.</summary>
    public string Grouping { get; init; } = "clustered";

    public bool Stacked => Grouping is "stacked" or "percentStacked";
    public bool PercentStacked => Grouping == "percentStacked";
    public bool VaryColors { get; init; }
    public double GapWidth { get; init; } = 150;
    public double Overlap { get; init; }
    public double FirstSliceAngle { get; init; }

    /// <summary>Whether a pie goes against the clock, as OpenDocument's do unless they are told otherwise.</summary>
    public bool Backwards { get; init; }
    public double HoleSize { get; init; }
    public List<ChartSeries> Series { get; init; } = [];
    public List<int> AxisIds { get; init; } = [];
}

/// <summary>An axis (c:catAx, c:valAx, c:dateAx, c:serAx).</summary>
public sealed class ChartAxis
{
    public required XElement Element { get; init; }
    public int Id { get; init; }

    /// <summary>catAx, valAx, dateAx or serAx.</summary>
    public string Kind => Element.Name.LocalName;

    public bool IsValue => Kind == "valAx";

    /// <summary>The side of the plot area it stands on with its marks and the labels next to it: b, l, r or t.</summary>
    public string Position { get; set; } = "l";

    /// <summary>The side its title and the label of its unit stand on.</summary>
    public string TitleSide { get; set; } = "l";

    public bool Deleted { get; init; }
    public double? Min { get; init; }
    public double? Max { get; init; }
    public bool Reversed { get; init; }
    public double? LogBase { get; init; }
    public double? MajorUnit { get; init; }
    public double? MinorUnit { get; init; }
    public string FormatCode { get; init; } = "General";
    public bool SourceLinked { get; init; }

    /// <summary>
    /// The number format the axis gives its labels, be it General; null where it takes that of the cells, as told or because it names none
    /// (measured in Excel: xlsx/print/c-formats).
    /// </summary>
    internal string? OwnFormat { get; init; }

    /// <summary>nextTo, high, low or none.</summary>
    public string TickLabelPosition { get; init; } = "nextTo";

    public string MajorTickMark { get; init; } = "cross";
    public string MinorTickMark { get; init; } = "cross";
    public int CrossAxisId { get; init; }

    /// <summary>autoZero, min or max; null when c:crossesAt gives a value.</summary>
    public string? Crosses { get; init; } = "autoZero";

    public double? CrossesAt { get; init; }

    /// <summary>between (values between the category ticks) or midCat (on them).</summary>
    public string CrossBetween { get; init; } = "between";

    public XElement? SpPr => Element.Element(Ns.C + "spPr");
    public XElement? TxPr => Element.Element(Ns.C + "txPr");
    public XElement? MajorGridlines => Element.Element(Ns.C + "majorGridlines");
    public XElement? MinorGridlines => Element.Element(Ns.C + "minorGridlines");
    public XElement? Title => Element.Element(Ns.C + "title");
    public bool Horizontal => Position is "b" or "t";
}

/// <summary>The parsed c:chartSpace.</summary>
public sealed class ChartModel
{
    public required XElement ChartSpace { get; init; }
    public required XElement Chart { get; init; }
    public List<ChartGroup> Groups { get; } = [];
    public List<ChartAxis> Axes { get; } = [];
    public XElement? PlotArea => Chart.Element(Ns.C + "plotArea");
    public XElement? Legend => Chart.Element(Ns.C + "legend");
    public XElement? Title => Chart.Element(Ns.C + "title");
    public bool AutoTitleDeleted { get; init; }

    /// <summary>
    /// Whether the switches a chart leaves out mean no. They mean yes, whatever the standard has for them, but in the files of
    /// Office 2007 (measured in Excel, PowerPoint and Word: xlsx/print/c-leftout, c-leftout07).
    /// </summary>
    public bool LeftOutIsNo { get; init; }

    /// <summary>Whether its days are counted from 1904 on.</summary>
    public bool Date1904 { get; init; }

    /// <summary>How many days more those have that are counted from 1900 on.</summary>
    internal const int From1904 = 1462;

    public IEnumerable<ChartSeries> AllSeries => Groups.SelectMany(g => g.Series);

    public ChartAxis? Axis(int id) => Axes.FirstOrDefault(a => a.Id == id);

    /// <param name="culture">The regional format numeric categories are shown in.</param>
    /// <param name="leftOutIsNo">See <see cref="LeftOutIsNo"/>.</param>
    /// <param name="date1904">Whether days are counted from 1904 on, where the chart itself is not asked (c:date1904): those of sheets count as their workbooks do.</param>
    public static ChartModel? Read(XDocument document, CultureInfo culture, bool leftOutIsNo = false, bool? date1904 = null)
    {
        var space = document.Root;
        var chart = space?.Element(Ns.C + "chart");
        if (space == null || chart == null)
            return null;

        var model = new ChartModel
        {
            ChartSpace = space,
            Chart = chart,
            AutoTitleDeleted = Says(chart, "autoTitleDeleted", leftOutIsNo, null),
            LeftOutIsNo = leftOutIsNo,
            Date1904 = date1904 ?? Says(space, "date1904", leftOutIsNo, null),
        };
        var plotArea = chart.Element(Ns.C + "plotArea");
        foreach (var element in plotArea?.Elements() ?? [])
        {
            var name = element.Name.LocalName;
            if (name.EndsWith("Chart", StringComparison.Ordinal))
                model.Groups.Add(ReadGroup(element, culture, leftOutIsNo, model.Date1904));
            else if (name is "catAx" or "valAx" or "dateAx" or "serAx")
                model.Axes.Add(ReadAxis(element, model.Groups, leftOutIsNo));
        }
        foreach (var axis in model.Axes)
            Place(axis, model);
        // The kinds lie over one another in an order of their own, wherever the file has them, and in the legend likewise; the same kind on the first axes lies beneath that on the second ones
        // (measured in Excel).
        var layered = model.Groups.OrderBy(g => g.Layer).ThenBy(g => model.Axes.Count == 0 || g.AxisIds.Count == 0 || g.AxisIds.Contains(model.Axes[0].Id) ? 0 : 1).ToList();
        model.Groups.Clear();
        model.Groups.AddRange(layered);
        // The name of one without a name tells its index, whatever its place (measured in all three programs).
        foreach (var series in model.AllSeries.Where(s => !s.IsNamed))
            series.Name = (culture.TwoLetterISOLanguageName == "de" ? "Datenreihen" : "Series") + (series.Index + 1).ToString(CultureInfo.InvariantCulture);
        // One whose cell has no words has none for Office either; LibreOffice calls it by its column.
        foreach (var series in model.AllSeries.Where(s => s.Name.Length == 0))
            series.Name = ChartRemarks.Read(series.Element, "name") ?? "";
        foreach (var group in model.Groups)
        {
            if (model.Axes.FirstOrDefault(a => model.CountsDays(a, group)) is { } dates)
                SpreadDates(group, dates, model.Date1904 ? From1904 : 0);
        }
        return model;
    }

    /// <summary>The culture of a language tag (invariant for none or an unknown one).</summary>
    public static CultureInfo Culture(string? lang)
    {
        try { return lang != null ? CultureInfo.GetCultureInfo(lang) : CultureInfo.InvariantCulture; }
        catch (CultureNotFoundException) { return CultureInfo.InvariantCulture; }
    }

    /// <summary>Whether an axis is one of a group's and counts its days: where it says so and, if its kind is left to the names, these are days.</summary>
    internal bool CountsDays(ChartAxis axis, ChartGroup group) =>
        group.AxisIds.Contains(axis.Id) && (Says(axis.Element, "auto") ? axis.Kind is "dateAx" or "catAx" && HasDates(group) : axis.Kind == "dateAx");

    /// <summary>Whether the first categories a group names are days: numbers in the format of a date.</summary>
    static bool HasDates(ChartGroup group) =>
        group.Series.FirstOrDefault(s => s.Categories.Count > 0) is { } named && NumberFormat.NamesDays(named.CategoryFormatCode) && named.CategoryNumbers.Exists(n => n != null);

    static ChartGroup ReadGroup(XElement element, CultureInfo culture, bool leftOutIsNo, bool date1904)
    {
        var type = element.Name.LocalName;
        return new ChartGroup
        {
            Element = element,
            Horizontal = Val(element, "barDir") == "bar",
            Grouping = Val(element, "grouping") ?? (type.StartsWith("bar", StringComparison.Ordinal) ? "clustered" : "standard"),
            // Areas and filled nets never vary theirs, and the others that have no such switch cannot leave it out.
            VaryColors = type is not ("areaChart" or "area3DChart" or "stockChart" or "surfaceChart" or "surface3DChart") && !(type == "radarChart" && Val(element, "radarStyle") == "filled")
                && Says(element, "varyColors", leftOutIsNo, null),
            GapWidth = Number(element, "gapWidth") ?? 150,
            Overlap = Number(element, "overlap") ?? (Val(element, "grouping") is "stacked" or "percentStacked" ? 100 : 0),
            FirstSliceAngle = Number(element, "firstSliceAng") ?? 0,
            Backwards = ChartRemarks.Read(element, "direction") == "counterClockwise",
            HoleSize = Number(element, "holeSize") ?? (element.Element(Ns.C + "holeSize") != null ? 10 : 0),
            // As the file lists them: what c:order says counts in none of the programs (measured).
            Series = element.Elements(Ns.C + "ser").Where(s => s.Annotation<Unseen>() == null).Select(s => ReadSeries(s, culture, date1904)).ToList(),
            AxisIds = element.Elements(Ns.C + "axId").Select(a => a.Int("val") ?? 0).ToList(),
        };
    }

    /// <summary>
    /// A date axis (c:dateAx, or either kind of axis that is told to choose by itself, c:auto, where the format of the categories' cells is
    /// that of a date, whatever the axis's own is: measured in all three programs with xlsx/print/c-dates; catalog: chart.axes) counts days,
    /// months or years from the first date to the last
    /// (c:baseTimeUnit; without it days where two dates lie less than four weeks apart, months where less than a year,
    /// else years): every unit is a category, every point lands in the category of its date and covers earlier points
    /// there, empty units stay empty (measured: 1 and 15 January share January, May without data keeps its place).
    /// The numbers of the categories become those of the units' first days, so the axis's number format labels them; their names stay those of the points.
    /// </summary>
    /// <param name="group">The group the axis is one of.</param>
    /// <param name="axis">The axis.</param>
    /// <param name="shift">How many days later the chart begins to count them than 1900.</param>
    static void SpreadDates(ChartGroup group, ChartAxis axis, int shift)
    {
        var withDates = group.Series.FirstOrDefault(s => s.Categories.Count > 0);
        if (withDates == null)
            return;
        var dates = withDates.CategoryNumbers.Select(d => d + shift).ToList();
        var known = dates.Where(d => d != null).Select(d => Math.Floor(d!.Value)).Distinct().OrderBy(d => d).ToList();
        if (known.Count == 0 || dates.Any(d => d == null) || known[0] < 0 || known[^1] > DateAxis.Last)
            return;
        var unit = Val(axis.Element, "baseTimeUnit");
        if (unit == null)
        {
            var step = known.Zip(known.Skip(1), (a, b) => b - a).DefaultIfEmpty(1).Min();
            unit = step < 28 ? "days" : step < 365 ? "months" : "years";
        }
        var first = DateTime.FromOADate(known[0]);
        int Slot(double serial)
        {
            var date = DateTime.FromOADate(Math.Floor(serial));
            return unit switch
            {
                "months" => (date.Year - first.Year) * 12 + date.Month - first.Month,
                "years" => date.Year - first.Year,
                _ => (int)(Math.Floor(serial) - known[0]),
            };
        }
        double Start(int slot) => unit switch
        {
            "months" => new DateTime(first.Year, first.Month, 1).AddMonths(slot).ToOADate(),
            "years" => new DateTime(first.Year, 1, 1).AddYears(slot).ToOADate(),
            _ => known[0] + slot,
        };
        var count = Slot(known[^1]) + 1;
        if (count <= 0 || count > 100000)
            return;
        var names = withDates.Categories.ToList();
        var told = new string[count];
        Array.Fill(told, "");
        for (var i = 0; i < dates.Count && i < names.Count; i++)
            told[Slot(dates[i]!.Value)] = names[i];
        Dictionary<int, T> Spread<T>(Dictionary<int, T> points) =>
            points.Where(p => p.Key < dates.Count).GroupBy(p => Slot(dates[p.Key]!.Value)).ToDictionary(g => g.Key, g => g.Last().Value);
        foreach (var series in group.Series)
        {
            series.Listed = (names, [.. series.Values], new(series.ValueFormats));
            var values = new List<double?>(Enumerable.Repeat<double?>(null, count));
            for (var i = 0; i < series.Values.Count && i < dates.Count; i++)
            {
                if (series.Values[i] is { } v)
                    values[Slot(dates[i]!.Value)] = v;
            }
            series.Values.Clear();
            series.Values.AddRange(values);
            var taken = dates.Select(d => Slot(d!.Value)).ToHashSet();
            series.Fillers.Clear();
            series.Fillers.UnionWith(Enumerable.Range(0, count).Where(k => !taken.Contains(k)));
            series.Categories.Clear();
            series.Categories.AddRange(told);
            series.CategoryNumbers.Clear();
            series.CategoryNumbers.AddRange(Enumerable.Range(0, count).Select(k => (double?)Start(k) - shift));
            series.CategoryFormats.Clear();
            var (points, formats) = (Spread(series.Points), Spread(series.ValueFormats));
            series.Points.Clear();
            foreach (var (slot, point) in points)
                series.Points[slot] = point;
            series.ValueFormats.Clear();
            foreach (var (slot, format) in formats)
                series.ValueFormats[slot] = format;
        }
        group.TimeUnit = unit;
        group.DatePlace = serial => Slot(serial + shift);
    }

    static ChartSeries ReadSeries(XElement ser, CultureInfo culture, bool date1904)
    {
        var (values, format) = Numbers(ser.Element(Ns.C + "val") ?? ser.Element(Ns.C + "yVal"));
        var categories = ser.Element(Ns.C + "cat") ?? ser.Element(Ns.C + "xVal");
        var (xValues, _) = Numbers(ser.Element(Ns.C + "xVal"));
        var (bubbleSizes, sizeFormat) = Numbers(ser.Element(Ns.C + "bubbleSize"));
        return new ChartSeries
        {
            BubbleSizes = bubbleSizes,
            SizeFormats = (sizeFormat, Formats(ser.Element(Ns.C + "bubbleSize"))),
            Element = ser,
            Index = ser.Element(Ns.C + "idx").Int("val") ?? 0,
            Name = Strings(ser.Element(Ns.C + "tx"), culture, date1904).FirstOrDefault() ?? "",
            IsNamed = ser.Element(Ns.C + "tx") != null,
            Categories = Strings(categories, culture, date1904),
            CategoryNumbers = ser.Element(Ns.C + "cat")?.Elements().FirstOrDefault()?.Name.LocalName is "numRef" or "numLit" ? Numbers(categories).Values : [],
            CategoryFormats = Formats(categories),
            OuterCategories = OuterLevels(categories),
            Values = values,
            XValues = xValues,
            FormatCode = format,
            ValueFormats = Formats(ser.Element(Ns.C + "val") ?? ser.Element(Ns.C + "yVal")),
            CategoryFormatCode = Cache(categories)?.Element(Ns.C + "formatCode")?.Value ?? "General",
            Points = ser.Elements(Ns.C + "dPt").Where(p => p.Element(Ns.C + "idx") != null)
                .GroupBy(p => p.Element(Ns.C + "idx").Int("val") ?? 0).ToDictionary(g => g.Key, g => g.Last()),
        };
    }

    /// <summary>
    /// Stands an axis on its side of the plot area. That follows from the kind of the chart and from where the axis crosses the other
    /// one, whatever c:axPos says (measured in Excel, PowerPoint and Word: xlsx/print/c-axissides; files other programs wrote have
    /// "l" for both axes of points): values run upwards, but with bars, and of the two axes of points or bubbles the first
    /// that the group names runs along. An axis stands where the other one begins, below or at the left, on the other side
    /// where that one runs backwards or where it crosses it at its greatest value. Its title goes with it, but where it
    /// crosses at a value of its own (c:crossesAt), below or at the left always.
    /// </summary>
    static void Place(ChartAxis axis, ChartModel model)
    {
        if (axis.Kind != "serAx" && model.Groups.Find(g => g.AxisIds.Contains(axis.Id)) is { } group)
        {
            var along = !axis.IsValue ? !group.Horizontal : group.IsScatter ? group.AxisIds[0] == axis.Id : group.Horizontal;
            var far = axis.Crosses == "max" != (model.Axes.Find(a => a.Id == axis.CrossAxisId)?.Reversed == true);
            axis.Position = along ? far ? "t" : "b" : far ? "r" : "l";
        }
        axis.TitleSide = axis.CrossesAt == null ? axis.Position : axis.Horizontal ? "b" : "l";
    }

    static ChartAxis ReadAxis(XElement element, IReadOnlyList<ChartGroup> groups, bool leftOutIsNo)
    {
        var scaling = element.Element(Ns.C + "scaling");
        var numFmt = element.Element(Ns.C + "numFmt");
        var crossesAt = Number(element, "crossesAt");
        var id = element.Element(Ns.C + "axId").Int("val") ?? 0;
        var users = groups.Where(g => g.AxisIds.Contains(id)).ToList();
        return new ChartAxis
        {
            Element = element,
            Id = id,
            Position = Val(element, "axPos") ?? "l",
            Deleted = Says(element, "delete", leftOutIsNo, null),
            Min = Number(scaling, "min"),
            Max = Number(scaling, "max"),
            Reversed = Val(scaling, "orientation") == "maxMin",
            LogBase = Number(scaling, "logBase"),
            MajorUnit = Number(element, "majorUnit"),
            MinorUnit = Number(element, "minorUnit"),
            FormatCode = numFmt.Str("formatCode") ?? "General",
            SourceLinked = numFmt.Bool("sourceLinked") ?? false,
            OwnFormat = numFmt.Bool("sourceLinked") == true ? null : numFmt.Str("formatCode"),
            TickLabelPosition = Val(element, "tickLblPos") ?? "nextTo",
            // Marks that are left out cross the axis, major and minor ones; in the files of Office 2007 the major ones lie outside
            // and there are no minor ones (measured like the switches; local/ticks-*, saved by 12.0000).
            MajorTickMark = TickMark(element, "majorTickMark", leftOutIsNo ? "out" : "cross"),
            MinorTickMark = TickMark(element, "minorTickMark", leftOutIsNo ? "none" : "cross"),
            CrossAxisId = element.Element(Ns.C + "crossAx").Int("val") ?? 0,
            Crosses = crossesAt == null ? Val(element, "crosses") ?? "autoZero" : null,
            CrossesAt = crossesAt,
            // Areas run from edge to edge where nothing is said.
            CrossBetween = Val(element, "crossBetween") ?? (users.Count > 0 && users.TrueForAll(g => g.IsArea) ? "midCat" : "between"),
        };
    }

    /// <summary>What a switch of the chart says (CT_Boolean): its val, else what it means to leave that out (see <see cref="LeftOutIsNo"/>).</summary>
    /// <param name="missing">What it means that there is no such element, for the few where that is the same in all files.</param>
    public bool Says(XElement? parent, string name, bool? missing = null) => Says(parent, name, LeftOutIsNo, missing);

    internal static bool Says(XElement? parent, string name, bool leftOutIsNo, bool? missing) =>
        parent?.Element(Ns.C + name) is not { } said ? missing ?? !leftOutIsNo : said.Attribute("val")?.Value is { } value ? value is not ("0" or "false") : !leftOutIsNo;

    public static string? Val(XElement? parent, string name) => parent?.Element(Ns.C + name).Str("val");

    static string TickMark(XElement axis, string name, string absent) =>
        axis.Element(Ns.C + name) is { } mark ? mark.Str("val") ?? "cross" : absent;

    public static double? Number(XElement? parent, string name) =>
        double.TryParse(Val(parent, name), NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;

    static XElement? Cache(XElement? data)
    {
        var source = data?.Elements().FirstOrDefault();
        return source?.Name.LocalName switch
        {
            "strRef" => source.Element(Ns.C + "strCache"),
            "numRef" => source.Element(Ns.C + "numCache"),
            "multiLvlStrRef" => source.Element(Ns.C + "multiLvlStrCache"),
            "strLit" or "numLit" or "multiLvlStrLit" => source,
            _ => null,
        };
    }

    /// <summary>
    /// Text values of c:tx or c:cat (the innermost level of multi-level categories). Numbers are told in the formats of their cells and
    /// have 31 characters at most, in a legend, in labels and in a data table under dates or bars, not at an axis (measured: xlsx/print/c-formats).
    /// </summary>
    static List<string> Strings(XElement? data, CultureInfo culture, bool date1904)
    {
        if (data?.Element(Ns.C + "v") is { } literal)
            return [literal.Value];
        var cache = Cache(data);
        if (cache == null)
            return [];
        if (cache.Name.LocalName is "multiLvlStrCache" or "multiLvlStrLit")
            cache = cache.Element(Ns.C + "lvl") is { } level ? new XElement(cache.Name, cache.Element(Ns.C + "ptCount"), level.Elements()) : cache;
        var (format, own) = (cache.Element(Ns.C + "formatCode")?.Value, Formats(data));
        return Points(cache).Select((v, i) => v == null ? "" : format != null && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)
            ? Short(NumberFormat.Format(d, own.GetValueOrDefault(i) ?? format, culture, date1904)) : v).ToList();

        static string Short(string name) => name.Length > 31 ? name[..31] : name;
    }

    /// <summary>The formats of single numbers of a cache (c:pt/@formatCode), by their index.</summary>
    static Dictionary<int, string> Formats(XElement? data)
    {
        var formats = new Dictionary<int, string>();
        foreach (var pt in Cache(data)?.Elements(Ns.C + "pt") ?? [])
        {
            if (pt.Str("formatCode") is { } format && pt.Int("idx") is { } index)
                formats[index] = format;
        }
        return formats;
    }

    /// <summary>The levels of multi-level categories beyond the innermost (c:multiLvlStrRef or c16ac:multiLvlStrLit).</summary>
    static List<List<string?>> OuterLevels(XElement? data)
    {
        var source = data?.Elements().FirstOrDefault();
        var cache = source?.Name.LocalName switch
        {
            "multiLvlStrRef" => source.Element(Ns.C + "multiLvlStrCache"),
            "multiLvlStrLit" => source,
            _ => null,
        };
        if (cache == null)
            return [];
        var count = Math.Clamp(cache.Element(Ns.C + "ptCount").Int("val") ?? 0, 0, MostPoints);
        return cache.Elements(Ns.C + "lvl").Skip(1).Select(level =>
        {
            var names = new List<string?>(Enumerable.Repeat<string?>(null, count));
            foreach (var pt in level.Elements(Ns.C + "pt"))
            {
                if (pt.Int("idx") is { } i && i >= 0 && i < count)
                    names[i] = pt.Element(Ns.C + "v")?.Value;
            }
            return names;
        }).ToList();
    }

    /// <summary>The cached numbers of c:val, c:xVal, c:plus … (c:numRef or c:numLit) with their format code.</summary>
    public static (List<double?> Values, string Format) Numbers(XElement? data)
    {
        var cache = Cache(data);
        if (cache == null)
            return ([], "General");
        var values = Points(cache).Select(v => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : (double?)null).ToList();
        return (values, cache.Element(Ns.C + "formatCode")?.Value ?? "General");
    }

    /// <summary>The most points of a series, whatever number a file says: those of a sheet's column.</summary>
    internal const int MostPoints = 1 << 20;

    static List<string?> Points(XElement cache)
    {
        var points = cache.Elements(Ns.C + "pt").Select(p => (Index: p.Int("idx") ?? 0, Value: p.Element(Ns.C + "v")?.Value)).ToList();
        var count = cache.Element(Ns.C + "ptCount").Int("val") ?? (points.Count == 0 ? 0 : points.Max(p => p.Index) + 1);
        var result = new List<string?>(Enumerable.Repeat<string?>(null, Math.Clamp(count, 0, MostPoints)));
        foreach (var (index, value) in points)
        {
            if (index >= 0 && index < result.Count)
                result[index] = value;
        }
        return result;
    }
}
