using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The document of a chart (chart:chart) as a chart of a sheet: its kind, title, legend, axes and series with the cells
/// they come from and their colors. A chart whose series name no cells of the workbook is none: the picture the file
/// keeps beside it stands for it.
/// </summary>
sealed class OdsChartReader
{
    static readonly XNamespace C = OdsNs.Chart;

    readonly Dictionary<string, (Dictionary<string, string> Chart, Dictionary<string, string> Graphic, Dictionary<string, string> Text)> styles = new(StringComparer.Ordinal);
    readonly Dictionary<string, XElement> gradients = new(StringComparer.Ordinal);
    readonly Worksheet sheet;
    readonly XElement chart;
    readonly Dictionary<string, string> renamed;

    /// <summary>Whether Excel wrote the file: it writes the places of bubbles across before those up, against the standard (ODF 1.3 part 3, 11.13).</summary>
    readonly bool acrossFirst;

    OdsChartReader(Worksheet sheet, XElement root, XElement? named, XElement chart, Dictionary<string, string> renamed, bool acrossFirst)
    {
        (this.sheet, this.chart, this.renamed, this.acrossFirst) = (sheet, chart, renamed, acrossFirst);
        foreach (var gradient in (named?.Elements(OdsNs.XOffice + "styles") ?? []).Concat(root.Elements(OdsNs.XOffice + "automatic-styles")).Elements(OdsNs.XDraw + "gradient"))
        {
            if ((string?)gradient.Attribute(OdsNs.XDraw + "name") is { } name)
                gradients[name] = gradient;
        }
        foreach (var style in root.Elements(OdsNs.XOffice + "automatic-styles").Elements(OdsNs.XStyle + "style"))
        {
            Dictionary<string, string> Said(string kind) => style.Elements(OdsNs.XStyle + kind).Attributes().Where(a => !a.IsNamespaceDeclaration)
                .GroupBy(a => a.Name.LocalName).ToDictionary(g => g.Key, g => g.First().Value, StringComparer.Ordinal);
            if ((string?)style.Attribute(OdsNs.XStyle + "name") is { } name)
                styles[name] = (Said("chart-properties"), Said("graphic-properties"), Said("text-properties"));
        }
    }

    /// <param name="styles">The document's named styles, which say the gradients.</param>
    /// <param name="renamed">The sheets the workbook names otherwise than the file.</param>
    public static Chart? Add(Worksheet sheet, byte[] content, byte[]? styles, (double Left, double Top, double Width, double Height) box, Dictionary<string, string> renamed, bool byExcel)
    {
        static XElement Root(byte[] part)
        {
            using var reader = OdfPackage.Reader(part);
            return XDocument.Load(reader).Root!;
        }
        var root = Root(content);
        return root.Element(OdsNs.XOffice + "body")?.Element(OdsNs.XOffice + "chart")?.Element(C + "chart") is { } chart
            ? new OdsChartReader(sheet, root, styles is { Length: > 0 } ? Root(styles) : null, chart, renamed, byExcel).Make(box) : null;
    }

    (Dictionary<string, string> Chart, Dictionary<string, string> Graphic, Dictionary<string, string> Text) Style(XElement? element) =>
        (string?)element?.Attribute(C + "style-name") is { } name && styles.TryGetValue(name, out var style) ? style : ([], [], []);

    static bool Yes(Dictionary<string, string> said, string name) => said.GetValueOrDefault(name) == "true";

    static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    static StyleColor? Paint(string? color) => OdsCellFormats.Color(color) is { Length: 8 } argb ? StyleColor.FromRgb(uint.Parse(argb.AsSpan(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)) : null;

    sealed record Part(XElement Element, string Class, string Values, string? Name, string? Words, string? Places, string? Sizes, bool Second);

    Chart? Make((double Left, double Top, double Width, double Height) box)
    {
        if (chart.Element(C + "plot-area") is not { } plot)
            return null;
        // How the chart is drawn as a whole stands with the chart or with its plot area, by the program that wrote it.
        var said = new Dictionary<string, string>(Style(chart).Chart, StringComparer.Ordinal);
        foreach (var (key, value) in Style(plot).Chart)
            said[key] = value;
        var kind = (string?)chart.Attribute(C + "class") ?? "chart:bar";
        var axes = plot.Elements(C + "axis").ToList();
        XElement? Axis(string dimension, bool second) => axes.FirstOrDefault(a => (string?)a.Attribute(C + "dimension") == dimension && ((string?)a.Attribute(C + "name") ?? "").StartsWith("secondary", StringComparison.Ordinal) == second);
        var words = Cells((string?)Axis("x", false)?.Element(C + "categories")?.Attribute(OdsNs.XTable + "cell-range-address"));
        var parts = new List<Part>();
        string? shared = null;
        foreach (var series in plot.Elements(C + "series"))
        {
            if (Cells((string?)series.Attribute(C + "values-cell-range-address")) is not { } values)
                continue;
            var own = (string?)series.Attribute(C + "class") ?? kind;
            var domains = series.Elements(C + "domain").Select(d => Cells((string?)d.Attribute(OdsNs.XTable + "cell-range-address"))).ToList();
            string? sizes = null, places = null;
            if (own == "chart:bubble")
            {
                // The values are the sizes, the places up and across the domains.
                if (acrossFirst && domains.Count > 1)
                    domains.Reverse(0, 2);
                if (domains.Count == 0 || domains[0] == null)
                    continue;
                (sizes, values, places) = (values, domains[0]!, domains.Count > 1 ? domains[1] : shared);
            }
            else if (own == "chart:scatter")
                places = domains.Count > 0 ? domains[0] : shared;
            shared = places ?? shared;
            parts.Add(new Part(series, own, values, Cells((string?)series.Attribute(C + "label-cell-address")), (string?)series.Attribute(OdsNs.XLoext + "label-string"), places ?? words, sizes,
                ((string?)series.Attribute(C + "attached-axis") ?? "").StartsWith("secondary", StringComparison.Ordinal)));
        }
        if (parts.Count == 0)
            return null;
        // Areas one behind the other stand in the file from the front to the back.
        if (parts.FindIndex(p => p.Class == "chart:area") is >= 0 and var front && parts.FindLastIndex(p => p.Class == "chart:area") is var back && !Yes(said, "stacked") && !Yes(said, "percentage") && !Yes(said, "three-dimensional")
            && !parts.Exists(p => p.Class == "chart:area" && Style(p.Element).Chart is var own && (Yes(own, "stacked") || Yes(own, "percentage"))))
            parts.Reverse(front, back - front + 1);
        // Of several kinds the chart begins with one on the first axes, whose looks are read for them.
        if (parts.Find(p => p.Class == kind) is not { Second: false } && parts.Find(p => !p.Second) is { } leading)
            kind = leading.Class;
        var made = Kind(kind, said, parts.Where(p => p.Class == kind).ToList());
        if (made is >= ChartKind.StockHighLowClose and <= ChartKind.StockVolumeOpenHighLowClose && parts.Count != (made == ChartKind.StockHighLowClose ? 3 : 4))
            made = ChartKind.Line;
        var source = ChartSource.Of(sheet, parts.Select(p => new SeriesSource(p.Values, p.Name, p.Places, p.Sizes, p.Places == null ? CategoryKind.Texts : ChartSource.KindOf(sheet, p.Places))));
        var result = sheet.AddChart(made, source, (box.Left, box.Top, box.Width > 0 ? box.Width : 360, box.Height > 0 ? box.Height : 216));
        var drawn = result.Series;
        for (var i = 0; i < drawn.Count && i < parts.Count; i++)
        {
            var (part, series) = (parts[i], drawn[i]);
            Try(() =>
            {
                if (part.Class != kind && Kind(part.Class, Style(part.Element).Chart, [part]) is var other && other != made)
                    series.Kind = other;
            });
            Try(() =>
            {
                if (part.Second)
                    series.OnSecondAxis = true;
            });
        }
        Try(() => Whole(result, said, plot));
        foreach (var (axis, of) in new[] { (Axis("x", false), result.CategoryAxis), (Axis("y", false), result.ValueAxis) })
        {
            if (of != null)
                Try(() => Line(axis, of));
        }
        for (var i = 0; i < drawn.Count && i < parts.Count; i++)
        {
            var (part, series) = (parts[i], drawn[i]);
            Try(() => Series(series, part));
        }
        if (parts.Exists(p => p.Second) && result.SecondValueAxis is { } beside)
            Try(() => Line(Axis("y", true), beside));
        return result;
    }

    static void Try(Action step)
    {
        try
        {
            step();
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException)
        {
        }
    }

    /// <summary>The kind of chart a class is with what the chart says of itself: stacked, in depth, with markers.</summary>
    ChartKind Kind(string of, Dictionary<string, string> said, List<Part> parts)
    {
        var (stacked, percent, deep) = (Yes(said, "stacked"), Yes(said, "percentage"), Yes(said, "three-dimensional"));
        ChartKind Of(ChartKind plain, ChartKind sum, ChartKind share) => percent ? share : stacked ? sum : plain;
        // The points of lines have marks unless the series or the chart say none.
        var marked = parts.Exists(p => (Style(p.Element).Chart.GetValueOrDefault("symbol-type") ?? said.GetValueOrDefault("symbol-type") ?? "none") != "none");
        var apart = parts.Exists(p => Number(Style(p.Element).Chart.GetValueOrDefault("pie-offset")) is > 0);
        switch (of)
        {
            case "chart:line":
                return deep ? ChartKind.Line3D : marked ? Of(ChartKind.LineMarkers, ChartKind.LineMarkersStacked, ChartKind.LineMarkersPercent) : Of(ChartKind.Line, ChartKind.LineStacked, ChartKind.LinePercent);
            case "chart:area":
                return deep ? Of(ChartKind.Area3D, ChartKind.Area3DStacked, ChartKind.Area3DPercent) : Of(ChartKind.Area, ChartKind.AreaStacked, ChartKind.AreaPercent);
            case "chart:circle":
                return deep ? apart ? ChartKind.Pie3DExploded : ChartKind.Pie3D : apart ? ChartKind.PieExploded : ChartKind.Pie;
            case "chart:ring":
                return apart ? ChartKind.DoughnutExploded : ChartKind.Doughnut;
            case "chart:scatter":
                {
                    var smooth = (said.GetValueOrDefault("interpolation") ?? parts.Select(p => Style(p.Element).Chart.GetValueOrDefault("interpolation")).FirstOrDefault(i => i != null)) is { } way && way != "none";
                    var lined = said.GetValueOrDefault("lines") != "false" && parts.Exists(p => Style(p.Element).Graphic.GetValueOrDefault("stroke") != "none");
                    return !lined ? ChartKind.Scatter : smooth ? marked ? ChartKind.ScatterSmoothMarkers : ChartKind.ScatterSmooth : marked ? ChartKind.ScatterLinesMarkers : ChartKind.ScatterLines;
                }
            case "chart:bubble":
                return ChartKind.Bubble;
            // Excel tells filled nets by the fill of their series alone.
            case "chart:radar":
                return parts.Exists(p => Style(p.Element).Graphic.GetValueOrDefault("fill") == "solid") ? ChartKind.RadarFilled : marked ? ChartKind.RadarMarkers : ChartKind.Radar;
            case "chart:filled-radar":
                return ChartKind.RadarFilled;
            case "chart:surface":
                return deep ? ChartKind.Surface : ChartKind.Contour;
            case "chart:stock":
                return parts.Count == 4 ? ChartKind.StockOpenHighLowClose : ChartKind.StockHighLowClose;
            default:
                return Yes(said, "vertical") ? deep ? Of(ChartKind.Bar3D, ChartKind.Bar3DStacked, ChartKind.Bar3DPercent) : Of(ChartKind.Bar, ChartKind.BarStacked, ChartKind.BarPercent)
                    : deep && Yes(said, "deep") ? ChartKind.Column3DDeep : deep ? Of(ChartKind.Column3D, ChartKind.Column3DStacked, ChartKind.Column3DPercent) : Of(ChartKind.Column, ChartKind.ColumnStacked, ChartKind.ColumnPercent);
        }
    }

    void Whole(Chart made, Dictionary<string, string> said, XElement plot)
    {
        var title = chart.Element(C + "title");
        made.Title = Text(title);
        if (made.Title is { Length: > 0 })
            Write(made.TitleText, title);
        if (chart.Element(C + "legend") is { } legend)
        {
            made.Legend = (string?)legend.Attribute(C + "legend-position") switch { "bottom" => LegendPosition.Bottom, "top" => LegendPosition.Top, "start" => LegendPosition.Left, "top-end" => LegendPosition.TopRight, _ => LegendPosition.Right };
            Write(made.LegendText, legend);
        }
        else
            made.Legend = null;
        made.EmptyCells = said.GetValueOrDefault("treat-empty-cells") switch { "use-zero" => EmptyCells.Zero, "ignore" => EmptyCells.Connect, _ => EmptyCells.Gap };
        made.ShowsHiddenCells = Yes(said, "include-hidden-cells");
        Fill(made.Look, Style(chart).Graphic);
        Fill(made.PlotLook, Style(plot.Element(C + "wall")).Graphic);
        var y = Style(plot.Elements(C + "axis").FirstOrDefault(a => (string?)a.Attribute(C + "dimension") == "y")).Chart;
        foreach (var group in made.Groups)
        {
            Try(() =>
            {
                if (Number(y.GetValueOrDefault("gap-width") ?? said.GetValueOrDefault("gap-width")) is { } gap)
                    group.GapWidth = (int)Math.Clamp(gap, 0, 500);
            });
            Try(() =>
            {
                if (Number(y.GetValueOrDefault("overlap") ?? said.GetValueOrDefault("overlap")) is { } over)
                    group.Overlap = (int)Math.Clamp(over, -100, 100);
            });
        }
    }

    void Line(XElement? from, ChartAxis axis)
    {
        if (from == null)
        {
            axis.Visible = false;
            return;
        }
        var (said, graphic, _) = Style(from);
        axis.Visible = said.GetValueOrDefault("visible") != "false";
        axis.Title = Text(from.Element(C + "title"));
        if (axis.Title is { Length: > 0 })
            Write(axis.TitleText, from.Element(C + "title"));
        if (said.GetValueOrDefault("display-label") == "false")
            axis.Labels = TickLabels.None;
        axis.GridLines = from.Elements(C + "grid").Any(g => (string?)g.Attribute(C + "class") != "minor");
        axis.MinorGridLines = from.Elements(C + "grid").Any(g => (string?)g.Attribute(C + "class") == "minor");
        foreach (var grid in from.Elements(C + "grid"))
            Stroke((string?)grid.Attribute(C + "class") == "minor" ? axis.MinorGridLineLook : axis.GridLineLook, Style(grid).Graphic);
        TickMarks Marks(string which) => (Yes(said, $"tick-marks-{which}-inner"), Yes(said, $"tick-marks-{which}-outer")) switch { (true, true) => TickMarks.Cross, (true, _) => TickMarks.Inside, (_, true) => TickMarks.Outside, _ => TickMarks.None };
        axis.MajorTicks = Marks("major");
        axis.MinorTicks = Marks("minor");
        Stroke(axis.Look, graphic);
        Write(axis.Text, from);
        // What only an axis of numbers has; the others refuse it.
        Try(() => axis.Reversed = Yes(said, "reverse-direction"));
        Try(() =>
        {
            if (Number(said.GetValueOrDefault("minimum")) is { } least)
                axis.Minimum = least;
        });
        Try(() =>
        {
            if (Number(said.GetValueOrDefault("maximum")) is { } most)
                axis.Maximum = most;
        });
        Try(() =>
        {
            if (Number(said.GetValueOrDefault("interval-major")) is > 0 and { } step)
                axis.MajorUnit = step;
        });
        Try(() =>
        {
            if (Yes(said, "logarithmic"))
                axis.LogBase = 10;
        });
    }

    void Series(ChartSeries series, Part part)
    {
        var (said, graphic, _) = Style(part.Element);
        if (part.Name == null && part.Words is { Length: > 0 } words)
            series.Name = words;
        var lines = part.Class is "chart:line" or "chart:scatter" or "chart:radar";
        if (Paint(lines ? graphic.GetValueOrDefault("stroke-color") ?? graphic.GetValueOrDefault("fill-color") : graphic.GetValueOrDefault("fill-color")) is { } color)
            series.Color = color;
        if (lines)
            Seen(series.Look, graphic);
        else if (graphic.GetValueOrDefault("fill") != "none")
            Try(() => Fill(series.Look, graphic));
        if (lines && said.GetValueOrDefault("symbol-type") is { } symbol)
        {
            series.Marker = symbol == "none" ? MarkerSymbol.None : symbol != "named-symbol" ? MarkerSymbol.Automatic : said.GetValueOrDefault("symbol-name") switch
            {
                "circle" => MarkerSymbol.Circle,
                "diamond" => MarkerSymbol.Diamond,
                "x" => MarkerSymbol.X,
                "asterisk" or "star" => MarkerSymbol.Star,
                "plus" => MarkerSymbol.Plus,
                "horizontal-bar" => MarkerSymbol.Dash,
                "square" => MarkerSymbol.Square,
                _ => MarkerSymbol.Triangle,
            };
            if (series.Marker != MarkerSymbol.None && OdsUnits.Points(said.GetValueOrDefault("symbol-width")) is { } wide)
                Try(() => series.MarkerSize = (int)Math.Clamp(Math.Round(wide), 2, 72));
        }
        if (part.Class is "chart:circle" or "chart:ring" && Number(said.GetValueOrDefault("pie-offset")) is > 0 and { } apart)
            Try(() => series.Explosion = (int)Math.Min(apart, 400));
        var (number, category) = (said.GetValueOrDefault("data-label-number") ?? "none", Yes(said, "data-label-text"));
        if (number != "none" || category)
            series.Labels = new DataLabels { Value = number is "value" or "value-and-percentage", Percent = number is "percentage" or "value-and-percentage", Category = category };
        foreach (var curve in part.Element.Elements(C + "regression-curve"))
        {
            var kind = Style(curve).Chart.GetValueOrDefault("regression-type") switch
            {
                "exponential" => TrendlineKind.Exponential,
                "logarithmic" => TrendlineKind.Logarithmic,
                "power" => TrendlineKind.Power,
                "polynomial" => TrendlineKind.Polynomial,
                "moving-average" => TrendlineKind.MovingAverage,
                "linear" => TrendlineKind.Linear,
                _ => (TrendlineKind?)null,
            };
            if (kind is { } known)
                Try(() => series.AddTrendline(new Trendline(known)));
        }
        // Points in colors of their own: each entry stands for as many as it repeats.
        var at = 0;
        foreach (var point in part.Element.Elements(C + "data-point"))
        {
            var count = (int)Math.Clamp(Number((string?)point.Attribute(C + "repeated")) ?? 1, 1, 1 << 20);
            if (count == 1 && at < 1000)
            {
                var place = at;
                var look = Style(point);
                if (look.Graphic.ContainsKey("fill-gradient-name") || look.Graphic.ContainsKey("fill-color"))
                    Try(() => Fill(series.Point(place).Look, look.Graphic));
                if (part.Class is "chart:circle" or "chart:ring" && Number(look.Chart.GetValueOrDefault("pie-offset")) is > 0 and { } alone)
                    Try(() => series.Point(place).Explosion = (int)Math.Min(alone, 400));
            }
            at += count;
        }
    }

    static string? Text(XElement? title) => title == null ? null : string.Join("\n", title.Elements(OdsNs.XText + "p").Select(p => p.Value)) is { Length: > 0 } text ? text : null;

    void Write(ChartText text, XElement? from)
    {
        var said = Style(from).Text;
        if (OdsUnits.Points(said.GetValueOrDefault("font-size")) is > 0 and { } size)
            text.FontSize = size;
        if (said.GetValueOrDefault("font-weight") is { } weight)
            text.Bold = OdsCellFormats.Bold(weight);
        if (said.GetValueOrDefault("font-style") is { } slant)
            text.Italic = slant is "italic" or "oblique";
        if (Paint(said.GetValueOrDefault("color")) is { } color)
            text.Color = color;
        if (said.GetValueOrDefault("font-family")?.Split(',')[0].Trim().Trim('\'', '"') is { Length: > 0 } family && family != sheet.Workbook.Styles.MinorFont)
            text.FontName = family;
    }

    void Fill(ShapeLook look, Dictionary<string, string> graphic)
    {
        if (graphic.GetValueOrDefault("fill") == "none")
            look.Filled = false;
        else if (graphic.GetValueOrDefault("fill") == "gradient" && gradients.GetValueOrDefault(graphic.GetValueOrDefault("fill-gradient-name") ?? "") is { } named && Gradient(named) is { } gradient)
        {
            look.Gradient = gradient;
            look.Round = (string?)named.Attribute(OdsNs.XDraw + "style") is "radial" or "ellipsoid";
        }
        else if (Paint(graphic.GetValueOrDefault("fill-color")) is { } color)
            look.Fill = color;
        if (Share(graphic.GetValueOrDefault("opacity")) is < 1 and var seen && (look.Fill != null || look.Gradient != null))
            look.Transparency = 1 - Math.Max(0, seen);
        Stroke(look, graphic);
    }

    static double? Share(string? text) => text?.EndsWith('%') == true ? Number(text[..^1]) / 100 : null;

    /// <summary>A line's color, its width and how far one sees through it.</summary>
    static void Stroke(ShapeLook look, Dictionary<string, string> graphic)
    {
        if (graphic.GetValueOrDefault("stroke") == "none")
            look.Lined = false;
        else if (Paint(graphic.GetValueOrDefault("stroke-color")) is { } line)
        {
            look.LineColor = line;
            Seen(look, graphic);
        }
    }

    static void Seen(ShapeLook look, Dictionary<string, string> graphic)
    {
        if (OdsUnits.Points(graphic.GetValueOrDefault("stroke-width")) is > 0 and <= 1584 and var width)
            look.LineWidth = width;
        if (Share(graphic.GetValueOrDefault("stroke-opacity")) is < 1 and var seen)
            look.LineTransparency = 1 - Math.Max(0, seen);
    }

    /// <summary>
    /// Colors that go over into one another: in a line at an angle in tenths of a degree against the clock, or in degrees where it says so,
    /// from above down at 0, or around a point with the color of the edge first. A border keeps the first color for its share.
    /// </summary>
    static GradientFill? Gradient(XElement gradient)
    {
        string? Said(string name) => (string?)gradient.Attribute(OdsNs.XDraw + name);
        if (Paint(Said("start-color")) is not { } start || Paint(Said("end-color")) is not { } end)
            return null;
        var border = Math.Clamp(Share(Said("border")) ?? 0, 0, 0.99);
        var angle = Said("angle") is { } text ? text.EndsWith("deg", StringComparison.Ordinal) ? Number(text[..^3]) : Number(text) / 10 : 0;
        var turned = ((90 - (angle ?? 0)) % 360 + 360) % 360;
        if (Said("style") is "linear" or null)
            return new GradientFill { Degree = turned, Stops = border > 0 ? [new(0, start), new(border, start), new(1, end)] : [new(0, start), new(1, end)] };
        if (Said("style") == "axial")
            return new GradientFill { Degree = turned, Stops = [new(0, start), new(0.5, end), new(1, start)] };
        var (x, y) = (Math.Clamp(Share(Said("cx")) ?? 0.5, 0, 1), Math.Clamp(Share(Said("cy")) ?? 0.5, 0, 1));
        return new GradientFill { Path = true, Left = x, Right = 1 - x, Top = y, Bottom = 1 - y, Stops = border > 0 ? [new(0, end), new(1 - border, start), new(1, start)] : [new(0, end), new(1, start)] };
    }

    /// <summary>Addresses of cells as a chart names them (Sheet1!$B$2:$B$7, areas apart in brackets); null where they are none of the workbook's.</summary>
    string? Cells(string? addresses)
    {
        var found = OdsReader.Addresses(addresses);
        if (found.Count == 0)
            return null;
        var areas = new List<string>();
        foreach (var (name, range) in found)
        {
            if (sheet.Workbook.Sheets.FirstOrDefault(s => s.Name == (renamed.GetValueOrDefault(name) ?? name)) is not { } home)
                return null;
            areas.Add(home.Absolute(range));
        }
        return areas.Count == 1 ? areas[0] : $"({string.Join(",", areas)})";
    }
}
