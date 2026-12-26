using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// A chart as the document an OpenDocument file has for one: its kind, title, legend, axes and series with the cells
/// they come from and their colors. What the kinds of OpenDocument do not tell apart (a pie of a pie, a contour) is
/// the kind it is made of.
/// </summary>
sealed class OdsChartWriter
{
    readonly Workbook book;
    readonly Chart chart;
    readonly Markup styles = Markup.Piece(), data = Markup.Piece(), named = Markup.Piece();
    readonly OdsNumberStyles numbers;
    int count, gradients;

    OdsChartWriter(Workbook book, Chart chart)
    {
        (this.book, this.chart) = (book, chart);
        numbers = new OdsNumberStyles(data, book.Culture, book.Styles);
    }

    /// <summary>The chart's document and its named styles, a part of its own Excel takes no chart without (measured).</summary>
    public static (byte[] Content, byte[] Styles)? Write(Workbook book, Chart chart, double width, double height)
    {
        if (chart.Groups.Count == 0 || Class(chart.Groups[0].Kind) == null)
            return null;
        var writer = new OdsChartWriter(book, chart);
        return (writer.Content(width, height), Document("office:document-styles").Start("office:styles").Raw(writer.named.Written).ToArray());
    }

    /// <summary>OpenDocument's class for a kind of chart, null for those it has none for.</summary>
    static string? Class(ChartKind kind) => kind switch
    {
        <= ChartKind.Bar3DPercent => "chart:bar",
        <= ChartKind.Line3D => "chart:line",
        <= ChartKind.Area3DPercent => "chart:area",
        <= ChartKind.BarOfPie => "chart:circle",
        <= ChartKind.DoughnutExploded => "chart:ring",
        <= ChartKind.ScatterLinesMarkers => "chart:scatter",
        <= ChartKind.Bubble3D => "chart:bubble",
        // Excel does not bear chart:filled-radar (it cannot save such a chart again): it tells the filled nets by the fill of their series, and writes them so itself.
        ChartKind.Radar or ChartKind.RadarMarkers or ChartKind.RadarFilled => "chart:radar",
        <= ChartKind.StockVolumeOpenHighLowClose => "chart:stock",
        <= ChartKind.ContourWireframe => "chart:surface",
        _ => null,
    };

    static bool Says(ChartKind kind, string word) => kind.ToString().Contains(word, StringComparison.Ordinal);

    byte[] Content(double width, double height)
    {
        var groups = chart.Groups;
        var kind = groups[0].Kind;
        var body = Markup.Piece();
        var stacked = Says(kind, "Stacked");
        var percent = Says(kind, "Percent");
        var whole = Style($" chart:three-dimensional=\"{Word(Says(kind, "3D") || kind is ChartKind.Surface or ChartKind.SurfaceWireframe)}\"{(kind == ChartKind.Column3DDeep ? " chart:deep=\"true\"" : "")} chart:vertical=\"{Word(Horizontal(kind))}\" chart:stacked=\"{Word(stacked)}\" chart:percentage=\"{Word(percent)}\" chart:include-hidden-cells=\"{Word(chart.ShowsHiddenCells)}\""
            + $" chart:treat-empty-cells=\"{chart.EmptyCells switch { EmptyCells.Zero => "use-zero", EmptyCells.Connect => "ignore", _ => "leave-gap" }}\"", Area(chart.Look, 0xFFFFFF, true), Font(chart.Text, 10));
        body.Start("office:chart").Start("chart:chart").Attr("chart:class", Class(kind)).Attr("svg:width", OdsWriter.Points(width)).Attr("svg:height", OdsWriter.Points(height)).Attr("chart:style-name", whole);
        // One Excel makes up is 1.2 times as large as the letters of the chart, else 18 pt, and bold (measured: what Excel writes into .ods).
        if (chart.ShowsTitle && chart.TitleShown is { Length: > 0 } title)
            Title(body, title, chart.TitleText, chart.HasTitle ? 14 : (chart.Text.FontSize ?? 15) * 1.2, !chart.HasTitle);
        if (chart.Legend is { } place)
        {
            body.Start("chart:legend").Attr("chart:legend-position", place switch { LegendPosition.Bottom => "bottom", LegendPosition.Top => "top", LegendPosition.Left => "start", LegendPosition.TopRight => "top-end", _ => "end" })
                .Attr("chart:style-name", Style("", Area(chart.LegendLook, null, false), Font(chart.LegendText, 10))).End();
        }
        static bool IsRound(ChartGroup group) => group.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded;
        var round = groups.All(IsRound);
        body.Start("chart:plot-area").Attr("chart:style-name", Style("", Area(chart.PlotLook, null, false), ""));
        // Areas one behind the other are written from the front to the back.
        var series = groups.SelectMany(g => (g.Kind == ChartKind.Area ? g.Series.Reverse() : g.Series).Select(s => (Group: g, Series: s))).ToList();
        // Pies among others stand on the other axes, which only say that they are there (measured: what Excel writes into .ods).
        var first = groups.FirstOrDefault(g => !g.OnSecondAxis && (round || !IsRound(g))) ?? groups[0];
        var points = first.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D;
        Axis(body, "x", "primary-x", chart.CategoryAxis, points ? null : series.Select(s => Cells(s.Series.Categories)).FirstOrDefault(c => c != null), null);
        if (!round)
            Axis(body, "y", "primary-y", chart.ValueAxis, null, first);
        else
            body.Start("chart:axis").Attr("chart:dimension", "y").Attr("chart:name", "primary-y").End();
        bool IsSecond(ChartGroup group) => !round && (group.OnSecondAxis || IsRound(group));
        if (groups.FirstOrDefault(IsSecond) is { } second)
        {
            if (IsRound(second))
                body.Start("chart:axis").Attr("chart:dimension", "y").Attr("chart:name", "secondary-y").End();
            else
                Axis(body, "y", "secondary-y", chart.SecondValueAxis, null, second);
        }
        foreach (var (group, one) in series)
            Series(body, group, one, IsRound(group), IsSecond(group));
        body.Start("chart:wall").Attr("chart:style-name", Style("", Area(chart.PlotLook, null, false), "")).End();
        body.End().End().End();

        return Document("office:document-content").Start("office:automatic-styles").Raw(data.Written).Raw(styles.Written).End().Start("office:body").Raw(body.Written).ToArray();
    }

    static Markup Document(string root)
    {
        var document = new Markup();
        document.Start(root);
        foreach (var (prefix, uri) in new[] { ("office", OdsNs.Office), ("style", OdsNs.Style), ("text", OdsNs.Text), ("table", OdsNs.Table), ("draw", OdsNs.Draw), ("fo", OdsNs.Fo), ("svg", OdsNs.Svg), ("chart", OdsNs.Chart), ("number", OdsNs.Number), ("loext", OdsNs.Loext) })
            document.Attr("xmlns:" + prefix, uri);
        return document.Attr("office:version", "1.3");
    }

    static bool Horizontal(ChartKind kind) => kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent;

    static string Word(bool value) => value ? "true" : "false";

    void Title(Markup body, string text, ChartText look, double size, bool bold = false)
    {
        body.Start("chart:title").Attr("chart:style-name", Style("", "", Font(look, size, bold)));
        foreach (var line in text.ReplaceLineEndings("\n").Split('\n'))
            body.Start("text:p").Text(line).End();
        body.End();
    }

    void Axis(Markup body, string dimension, string name, ChartAxis? axis, string? categories, ChartGroup? group)
    {
        var said = new StringBuilder();
        var format = "";
        void Say(string property, string? value)
        {
            if (value != null)
                said.Append(' ').Append(property).Append("=\"").Append(value).Append('"');
        }
        static string? Number(double? value) => value?.ToString("R", CultureInfo.InvariantCulture);
        var shown = axis is { Visible: true };
        Say("chart:display-label", Word(shown && axis!.Labels != TickLabels.None));
        Say("chart:visible", Word(shown));
        if (axis != null)
        {
            Say("chart:minimum", Number(axis.Minimum));
            Say("chart:maximum", Number(axis.Maximum));
            Say("chart:interval-major", Number(axis.MajorUnit));
            if (axis is { MajorUnit: { } major, MinorUnit: > 0 and { } minor })
                Say("chart:interval-minor-divisor", Math.Max(1, (int)Math.Round(major / minor)).ToString(CultureInfo.InvariantCulture));
            Say("chart:logarithmic", Word(axis.LogBase != null));
            Say("chart:reverse-direction", Word(axis.Reversed));
            Say("chart:tick-marks-major-inner", Word(axis.MajorTicks is TickMarks.Inside or TickMarks.Cross));
            Say("chart:tick-marks-major-outer", Word(axis.MajorTicks is TickMarks.Outside or TickMarks.Cross));
            Say("chart:tick-marks-minor-inner", Word(axis.MinorTicks is TickMarks.Inside or TickMarks.Cross));
            Say("chart:tick-marks-minor-outer", Word(axis.MinorTicks is TickMarks.Outside or TickMarks.Cross));
            Say("chart:link-data-style-to-source", Word(axis.NumberFormat == null));
            if (axis.NumberFormat is { Length: > 0 } code)
                format = numbers.Style(NumberFormat.Parse(code)).Name;
        }
        if (group != null && group.Kind <= ChartKind.Bar3DPercent)
        {
            Say("chart:gap-width", (group.GapWidth ?? 150).ToString(CultureInfo.InvariantCulture));
            Say("chart:overlap", (group.Overlap ?? 0).ToString(CultureInfo.InvariantCulture));
        }
        body.Start("chart:axis").Attr("chart:dimension", dimension).Attr("chart:name", name)
            .Attr("chart:style-name", Style(said.ToString(), axis == null ? " draw:stroke=\"none\"" : Line(axis.Look, 0xD9D9D9), axis == null ? "" : Font(axis.Text, 10), format));
        if (axis is { Title: { Length: > 0 } title })
            Title(body, title, axis.TitleText, 10);
        if (categories != null)
            body.Start("chart:categories").Attr("table:cell-range-address", categories).End();
        if (axis is { GridLines: true })
            body.Start("chart:grid").Attr("chart:class", "major").Attr("chart:style-name", Style("", Line(axis.GridLineLook, 0xD9D9D9), "")).End();
        if (axis is { MinorGridLines: true })
            body.Start("chart:grid").Attr("chart:class", "minor").Attr("chart:style-name", Style("", Line(axis.MinorGridLineLook, 0xF2F2F2), "")).End();
        body.End();
    }

    void Series(Markup body, ChartGroup group, ChartSeries series, bool round, bool second)
    {
        var kind = group.Kind;
        var bubble = kind is ChartKind.Bubble or ChartKind.Bubble3D;
        if (Cells(bubble ? series.Sizes ?? series.Values : series.Values) is not { } values)
            return;
        var lines = kind is >= ChartKind.Line and <= ChartKind.Line3D or >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers or ChartKind.Radar or ChartKind.RadarMarkers;
        var color = series.Color is { } own && book.Styles.Resolve(own) is { } rgb ? rgb : Accent(series.Index);
        var said = new StringBuilder();
        if (lines)
        {
            said.Append(" chart:symbol-type=\"").Append(series.Marker switch { MarkerSymbol.None => "none", MarkerSymbol.Automatic => "automatic", _ => "named-symbol" }).Append('"');
            if (series.Marker is not (MarkerSymbol.None or MarkerSymbol.Automatic))
            {
                said.Append(" chart:symbol-name=\"").Append(series.Marker switch
                {
                    MarkerSymbol.Circle => "circle",
                    MarkerSymbol.Diamond => "diamond",
                    MarkerSymbol.Triangle => "arrow-up",
                    MarkerSymbol.X => "x",
                    MarkerSymbol.Star => "asterisk",
                    MarkerSymbol.Plus => "plus",
                    MarkerSymbol.Dash or MarkerSymbol.Dot => "horizontal-bar",
                    _ => "square",
                }).Append('"');
            }
            var size = OdsWriter.Points(series.MarkerSize);
            said.Append($" chart:symbol-width=\"{size}\" chart:symbol-height=\"{size}\"");
            if (series.Smooth)
                said.Append(" chart:interpolation=\"cubic-spline\"");
        }
        if (chart.Groups is { Count: > 1 } several && (kind != several[0].Kind || kind <= ChartKind.Bar3DPercent))
            said.Append($" chart:stacked=\"{Word(Says(kind, "Stacked"))}\" chart:percentage=\"{Word(Says(kind, "Percent"))}\"{(kind <= ChartKind.Bar3DPercent ? $" chart:vertical=\"{Word(Horizontal(kind))}\"" : "")}");
        if (series.Labels is { } labels)
        {
            said.Append(" chart:data-label-number=\"").Append((labels.Value, labels.Percent) switch { (true, true) => "value-and-percentage", (_, true) => "percentage", (true, _) => "value", _ => "none" }).Append('"');
            said.Append($" chart:data-label-text=\"{Word(labels.Category)}\"");
        }
        if (round && series.Explosion > 0)
            said.Append($" chart:pie-offset=\"{series.Explosion.ToString(CultureInfo.InvariantCulture)}\"");
        var look = lines ? (series.Look.Lined || kind != ChartKind.Scatter ? Line(series.Look, color) : " draw:stroke=\"none\"") + $" draw:fill=\"none\" draw:fill-color=\"{OdsWriter.Hex(color)}\""
            : Fill(series.Look, color) + (series.Look is { Lined: true, LineColor: not null } edged ? Line(edged, color) : " draw:stroke=\"none\"");
        body.Start("chart:series").Attr("chart:style-name", Style(said.ToString(), look, "")).Attr("chart:values-cell-range-address", values)
            .Attr("chart:class", Class(kind)).Attr("chart:attached-axis", second ? "secondary-y" : "primary-y");
        if (Cells(series.NameFormula) is { } named)
            body.Attr("chart:label-cell-address", named);
        else if (series.Name.Length > 0)
            body.Attr("loext:label-string", series.Name);
        if (bubble && Cells(series.Values) is { } heights)
            body.Start("chart:domain").Attr("table:cell-range-address", heights).End();
        if ((bubble || kind is >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers) && Cells(series.Categories) is { } places)
            body.Start("chart:domain").Attr("table:cell-range-address", places).End();
        foreach (var trend in series.Trendlines)
        {
            var type = trend.Kind switch { TrendlineKind.Exponential => "exponential", TrendlineKind.Logarithmic => "logarithmic", TrendlineKind.Power => "power", TrendlineKind.Polynomial => "polynomial", TrendlineKind.MovingAverage => "moving-average", _ => "linear" };
            body.Start("chart:regression-curve").Attr("chart:style-name", Style($" chart:regression-type=\"{type}\"", $" draw:stroke=\"solid\" svg:stroke-color=\"{OdsWriter.Hex(color)}\"", "")).End();
        }
        // Slices each in a color of their own.
        if (round && group.VariesColors && Count(series.Values) is > 0 and <= 200 and var slices)
        {
            for (var i = 0; i < slices; i++)
            {
                var point = series.Point(i);
                var fill = point.Look.Fill is { } given && given != series.Look.Fill && book.Styles.Resolve(given) is { } paint ? paint : Accent(i);
                body.Start("chart:data-point").Attr("chart:style-name", Style("", $" draw:fill=\"solid\" draw:fill-color=\"{OdsWriter.Hex(fill)}\"", "")).End();
            }
        }
        body.End();
    }

    /// <summary>The color charts give the series or slice of a number: the theme's six accents in turn, darker the second time round.</summary>
    uint Accent(int index) => book.Styles.Resolve(StyleColor.FromTheme(4 + index % 6, index / 6 % 2 == 1 ? -0.4 : 0)) ?? 0x4472C4;

    /// <summary>The cells of a chart's reference as addresses, one after the other; null where it names none in this workbook.</summary>
    string? Cells(string? reference)
    {
        if (string.IsNullOrEmpty(reference) || Ranges(reference) is not { } ranges)
            return null;
        // The sheet is named without a sign of fixed places, which Excel would take for a part of its name.
        return string.Join(" ", ranges.Select(r => OdsFormulaWriter.Address(r.Sheet, r.Range, absolute: true)[1..].Replace(":$" + OdsFormulaWriter.Quoted(r.Sheet.Name) + ".", ":.", StringComparison.Ordinal)));
    }

    int Count(string? reference) => Ranges(reference ?? "") is { } ranges ? (int)Math.Min(ranges.Sum(r => r.Range.Count), int.MaxValue) : 0;

    List<(Worksheet Sheet, RangeRef Range)>? Ranges(string reference)
    {
        var ranges = new List<(Worksheet, RangeRef)>();
        if (Formulas.FormulaParser.TryParse(reference.TrimStart('='), 0, 0) is not { } parsed)
            return null;
        return Take(parsed.Root) && ranges.Count > 0 ? ranges : null;

        bool Take(Formulas.Node node)
        {
            switch (node)
            {
                case Formulas.ParenNode paren:
                    return Take(paren.Inner);
                case Formulas.BinaryNode { Op: Formulas.BinaryOp.Union }:
                    var areas = new Stack<Formulas.Node>();
                    for (; node is Formulas.BinaryNode { Op: Formulas.BinaryOp.Union } both; node = both.Left)
                        areas.Push(both.Right);
                    var taken = Take(node);
                    while (taken && areas.TryPop(out var area))
                        taken = Take(area);
                    return taken;
                case Formulas.RefNode { Sheet: { Book: null or "0", First: { } first, Last: null } } cells when book.Sheets.FirstOrDefault(s => s.Name.Equals(first, StringComparison.OrdinalIgnoreCase)) is { } sheet:
                    ranges.Add((sheet, cells.Resolve(0, 0)));
                    return true;
                case Formulas.NameNode name when book.Names.Find(name.Name, name.Sheet?.First is { } home ? book.Sheets.FirstOrDefault(s => s.Name.Equals(home, StringComparison.OrdinalIgnoreCase)) : chart.Sheet)?.Parts is { Root: Formulas.RefNode } at:
                    return Take(at.Root);
                default:
                    return false;
            }
        }
    }

    // ---------------------------------------------------------------- styles

    string Style(string properties, string graphic, string text, string format = "")
    {
        var name = "ch" + (++count).ToString(CultureInfo.InvariantCulture);
        styles.Start("style:style").Attr("style:name", name).Attr("style:family", "chart").Attr("style:data-style-name", format.Length > 0 ? format : null);
        if (properties.Length > 0)
            styles.Raw("<style:chart-properties" + properties + "/>");
        if (graphic.Length > 0)
            styles.Raw("<style:graphic-properties" + graphic + "/>");
        if (text.Length > 0)
            styles.Raw("<style:text-properties" + text + "/>");
        styles.End();
        return name;
    }

    string Area(ShapeLook look, uint? usual, bool framed) => Fill(look, usual) + (framed ? Line(look, 0xD9D9D9) : " draw:stroke=\"none\"");

    string Line(ShapeLook look, uint usual) => !look.Lined ? " draw:stroke=\"none\""
        : $" draw:stroke=\"solid\" svg:stroke-width=\"{OdsWriter.Points(look.LineWidth)}\" svg:stroke-color=\"{OdsWriter.Hex(look.LineColor is { } own && book.Styles.Resolve(own) is { } color ? color : usual)}\""
            + (look.LineTransparency is > 0 and var through ? $" svg:stroke-opacity=\"{Share(1 - through)}\"" : "");

    static string Share(double share) => Math.Round(share * 100).ToString(CultureInfo.InvariantCulture) + "%";

    /// <summary>
    /// How a part is filled: with a color, with colors that go over into one another, of which OpenDocument tells the first and the
    /// last, or with the color a pattern has from afar.
    /// </summary>
    string Fill(ShapeLook look, uint? usual)
    {
        uint? Seen(StyleColor? color) => color is { } own ? book.Styles.Resolve(own) : null;
        var fill = look.Fill is { } plain ? Seen(plain) : look.Pattern is { } pattern && Seen(pattern.Foreground) is { } fore && Seen(pattern.Background) is { } back ? Mixed(fore, back) : look.Filled ? usual : null;
        var through = look.Filled && look.Transparency is > 0 and var some ? $" draw:opacity=\"{Share(1 - some)}\"" : "";
        if (look.Gradient is { Stops.Count: > 1 } gradient && Seen(gradient.Stops[0].Color) is { } first && Seen(gradient.Stops[^1].Color) is { } last)
        {
            var name = "g" + (++gradients).ToString(CultureInfo.InvariantCulture);
            // Angles are tenths of a degree against the clock, from above down at 0; around a point the color at the edge comes first (measured in files of Excel).
            named.Start("draw:gradient").Attr("draw:name", name).Attr("draw:style", !gradient.Path ? "linear" : look.Round ? "radial" : "rectangular");
            if (gradient.Path)
                named.Attr("draw:cx", Share((gradient.Left + 1 - gradient.Right) / 2)).Attr("draw:cy", Share((gradient.Top + 1 - gradient.Bottom) / 2));
            else
                named.Attr("draw:angle", ((int)Math.Round((450 - gradient.Degree) % 360 * 10)).ToString(CultureInfo.InvariantCulture));
            named.Attr("draw:start-color", OdsWriter.Hex(gradient.Path ? last : first)).Attr("draw:end-color", OdsWriter.Hex(gradient.Path ? first : last))
                .Attr("draw:start-intensity", "100%").Attr("draw:end-intensity", "100%").End();
            return $" draw:fill=\"gradient\" draw:fill-gradient-name=\"{name}\" draw:fill-color=\"{OdsWriter.Hex(Mixed(first, last))}\"" + through;
        }
        return fill is { } color ? $" draw:fill=\"solid\" draw:fill-color=\"{OdsWriter.Hex(color)}\"" + through : " draw:fill=\"none\"";
    }

    /// <summary>The color halfway between two.</summary>
    static uint Mixed(uint one, uint other) => ((one & 0xFEFEFE) >> 1) + ((other & 0xFEFEFE) >> 1);

    string Font(ChartText text, double usual, bool bold = false)
    {
        var size = (text.FontSize ?? usual).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
        var color = text.Color is { } own && book.Styles.Resolve(own) is { } rgb ? OdsWriter.Hex(rgb) : null;
        var family = text.FontName is { Length: > 0 } name && !name.StartsWith('+') ? name : book.Styles.MinorFont;
        return (color == null ? "" : $" fo:color=\"{color}\"") + $" fo:font-family=\"{XmlOut.Escape(family ?? "Calibri", attribute: true)}\" fo:font-size=\"{size}\"" + (text.Bold || bold ? " fo:font-weight=\"bold\"" : "") + (text.Italic ? " fo:font-style=\"italic\"" : "");
    }
}
