using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Pptx.Charts;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Ods;
using FreeSlate.Xlsx.Xlsb;
using ChartAxis = FreeSlate.Pptx.Charts.ChartAxis;
using ChartGroup = FreeSlate.Pptx.Charts.ChartGroup;
using ChartSeries = FreeSlate.Pptx.Charts.ChartSeries;
using NumberFormat = FreeSlate.Xlsx.Formats.NumberFormat;

namespace FreeSlate.Odf;

/// <summary>
/// A chart as a document of its own, as OpenDocument keeps them within others: the counterpart of <see cref="OdfChart"/>. Its numbers
/// stand in a table within it, and every look is said as the engine draws it.
/// </summary>
sealed class OdfChartWriter
{
    public const string MediaType = "application/vnd.oasis.opendocument.chart";

    /// <summary>What the table within a chart is called.</summary>
    const string Own = "local-table";

    static XName H(string name) => OdfNs.Chart + name;
    static XName T(string name) => OdfNs.Table + name;
    static XName Loext(string name) => OdfNs.Loext + name;
    static XAttribute Say(string name, string value) => new(H(name), value);
    static XAttribute Say(string name, bool value) => new(H(name), value ? "true" : "false");
    static string Real(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    static string Whole(double value) => Math.Round(value).ToString(CultureInfo.InvariantCulture);

    readonly OdfOutput output;
    readonly ChartRenderer.Looks looks;
    readonly ChartModel model;
    readonly OdfPaintWriter paint;
    readonly Culture culture;
    readonly Markup data = Markup.Piece();
    readonly OdsNumberStyles numbers;

    /// <summary>The chart's own table: the head of each column and its cells.</summary>
    readonly List<(XElement Head, List<XElement> Cells)> table = [];

    OdfChartWriter(OdfOutput output, ChartRenderer.Looks looks, CultureInfo culture)
    {
        (this.output, this.looks, model, paint) = (output, looks, looks.Model, new OdfPaintWriter(output));
        this.culture = Culture.Get(culture.Name.Length > 0 ? culture.Name : "en-US");
        numbers = new OdsNumberStyles(data, this.culture, Workbook.Create("1").Styles);
    }

    /// <summary>The chart as the package of a document.</summary>
    /// <param name="shapes">Writes the shapes that lie on it.</param>
    public static byte[] Write(ChartRenderer.Looks looks, CultureInfo culture, int depth, Func<OdfOutput, IEnumerable<XElement>?>? shapes = null, XElement? meta = null, string? password = null)
    {
        var output = new OdfOutput(MediaType, depth);
        var writer = new OdfChartWriter(output, looks, culture);
        var chart = writer.Chart(shapes?.Invoke(output) ?? []);
        writer.AddFormats();
        return output.Finish(new XElement(OdfNs.Office + "chart", chart), [], meta ?? new XElement(OdfNs.Office + "meta", new XElement(OdfNs.Meta + "generator", OdfOutput.Generator)), new XElement(OdfNs.Office + "settings"), password);
    }

    // ---------------------------------------------------------------- styles

    /// <summary>The name of a style: what it says of the chart, how its parts are painted, its letters and the format of its numbers.</summary>
    XAttribute Style(IEnumerable<XObject?> chart, IEnumerable<XAttribute> graphic, TextRenderer.RunLook? letters = null, params XAttribute?[] formats) => new(H("style-name"), output.Pages.Style("chart",
        [.. formats, new XElement(OdfNs.Style + "chart-properties", chart), new XElement(OdfNs.Style + "graphic-properties", graphic), letters != null ? OdfTextWriter.Properties(letters) : null]));

    IEnumerable<XAttribute> Painted((Fill Fill, Outline? Line) look) => [.. paint.Fill(look.Fill, looks.Size.Width, looks.Size.Height), .. paint.Line(look.Line, ends: false)];

    /// <summary>The style of a format for numbers; null for none.</summary>
    /// <param name="unit">What the numbers are divided by before they are shown.</param>
    XAttribute? Format(string? code, string name = "data-style-name", double unit = 1)
    {
        if (string.IsNullOrEmpty(code))
            return null;
        // The formats of days and times every language has its own of are known by their American codes.
        var id = NumberFormat.BuiltInId(code.Replace("\\", "", StringComparison.Ordinal)) is >= 14 and <= 22 and var known ? known : 0;
        var style = "F" + numbers.Style(NumberFormat.Parse(id > 0 ? culture.Words.BuiltIn[id] : code)).Name[1..];
        if (id == 14)
            dates.Add(style);
        if (unit != 1)
        {
            var scaled = style + "U" + Real(unit).Replace('.', '_');
            units[scaled] = (style, unit);
            style = scaled;
        }
        return new XAttribute(OdfNs.Style + name, style);
    }

    /// <summary>The styles of the language's short date, which another language shows as its own.</summary>
    readonly HashSet<string> dates = [];

    /// <summary>Styles that divide the numbers another one shows first: its name, and by what.</summary>
    readonly Dictionary<string, (string Style, double Unit)> units = [];

    /// <summary>Puts the formats that were named among the styles, under names of their own.</summary>
    void AddFormats()
    {
        var written = Encoding.UTF8.GetString(data.Written);
        if (written.Length == 0)
            return;
        var declared = string.Concat(OdfNs.Usual.Select(u => $" xmlns:{u.Prefix}=\"{u.Name.NamespaceName}\""));
        var styles = XElement.Parse($"<x{declared}>{written}</x>", LoadOptions.PreserveWhitespace).Elements().ToList();
        static IEnumerable<XAttribute> Names(XElement style) => style.DescendantsAndSelf().Attributes().Where(a => a.Name == OdfNs.Style + "name" || a.Name == OdfNs.Style + "apply-style-name");
        foreach (var style in styles)
        {
            foreach (var name in Names(style))
                name.Value = "F" + name.Value[1..];
            if (dates.Contains((string?)style.Attribute(OdfNs.Style + "name") ?? ""))
                style.SetAttributeValue(OdfNs.Number + "automatic-order", "true");
            output.Pages.Made.Add(new XElement(style));
        }
        foreach (var (scaled, (from, unit)) in units)
        {
            foreach (var style in styles.Where(s => (string?)s.Attribute(OdfNs.Style + "name") is { } name && (name == from || name.StartsWith(from + "P", StringComparison.Ordinal))))
            {
                var made = new XElement(style);
                foreach (var name in Names(made))
                    name.Value = scaled + name.Value[from.Length..];
                foreach (var number in made.Descendants(OdfNs.Number + "number"))
                    number.SetAttributeValue(OdfNs.Number + "display-factor", Real(unit));
                output.Pages.Made.Add(made);
            }
        }
    }

    // ---------------------------------------------------------------- the table

    static XElement Cell(double? number) => number is { } value && double.IsFinite(value)
        ? new XElement(T("table-cell"), new XAttribute(OdfNs.Office + "value-type", "float"), new XAttribute(OdfNs.Office + "value", Real(value)), new XElement(OdfNs.Text + "p", Real(value)))
        : new XElement(T("table-cell"));

    static XElement Cell(string words, List<string>? levels = null) => new(T("table-cell"), words.Length > 0 ? new XAttribute(OdfNs.Office + "value-type", "string") : null, Paragraph(words),
        levels != null ? new XElement(OdfNs.Text + "list", levels.Select(l => new XElement(OdfNs.Text + "list-item", Paragraph(l)))) : null);

    static XElement Counted(XElement cell, double number)
    {
        cell.Add(new XAttribute(Ns.C + "v", Real(number)));
        return cell;
    }

    static XElement Paragraph(string words)
    {
        var spaced = true;
        return new XElement(OdfNs.Text + "p", OdfTextWriter.Written(words.Replace("\r", "", StringComparison.Ordinal), ref spaced));
    }

    static string Letters(int column)
    {
        var name = "";
        for (column++; column > 0; column = (column - 1) / 26)
            name = (char)('A' + (column - 1) % 26) + name;
        return name;
    }

    /// <summary>Puts a column into the table; one that is there already is used again.</summary>
    /// <returns>The addresses of its cells and of its head.</returns>
    (string Cells, string Head) Column(string head, List<XElement> cells, bool shared = false)
    {
        var at = shared ? table.FindIndex(c => c.Cells.Count == cells.Count && c.Cells.Zip(cells).All(p => XNode.DeepEquals(p.First, p.Second))) : -1;
        if (at < 0)
        {
            at = table.Count;
            table.Add((Cell(head), cells));
        }
        var name = Letters(at);
        return ($"{Own}.${name}$2:.${name}${Math.Max(cells.Count, 1) + 1}", $"{Own}.${name}$1");
    }

    XElement Table()
    {
        var rows = table.Max(c => c.Cells.Count);
        return new XElement(T("table"), new XAttribute(T("name"), Own),
            new XElement(T("table-header-columns"), new XElement(T("table-column"))),
            table.Count > 1 ? new XElement(T("table-columns"), new XElement(T("table-column"), table.Count > 2 ? new XAttribute(T("number-columns-repeated"), table.Count - 1) : null)) : null,
            new XElement(T("table-header-rows"), new XElement(T("table-row"), table.Select(c => c.Head))),
            new XElement(T("table-rows"), Enumerable.Range(0, rows).Select(row => new XElement(T("table-row"), table.Select(c => row < c.Cells.Count ? c.Cells[row] : Cell((double?)null))))));
    }

    /// <summary>The first column: the names of the points, which all series share.</summary>
    /// <returns>Its address where the chart has names, else null.</returns>
    string? Names(ChartAxis? axis)
    {
        var count = model.AllSeries.Select(s => (s.Listed?.Values ?? s.Values).Count).DefaultIfEmpty(0).Max();
        var named = model.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).FirstOrDefault(s => s.Categories.Count > 0 || s.CategoryNumbers.Count > 0 || s.Listed != null);
        if (named == null)
        {
            Column("", [.. Enumerable.Range(1, Math.Max(count, 1)).Select(i => Cell(i.ToString(CultureInfo.InvariantCulture)))]);
            return null;
        }
        if (axis?.Kind == "dateAx" || named.CategoryNumbers.Count > 0)
        {
            var (days, format) = ChartModel.Numbers(named.Element.Element(Ns.C + "cat"));
            if (days.Exists(d => d != null))
            {
                // Files that count from 1904 name days that stand elsewhere here.
                var shift = model.Date1904 && NumberFormat.Parse(axis?.OwnFormat ?? format).IsDateTime ? ChartModel.From1904 : 0;
                // LibreOffice takes numbers for days: those that are only names, such as years, stand as words, and for this engine as numbers too.
                if (axis?.Kind != "dateAx")
                    return Column("", [.. days.Select((d, i) => d == null || looks.Category(named, i) is not { Length: > 0 } shown ? Cell(d + shift) : Counted(Cell(shown), d.Value + shift))]).Cells;
                return Column("", [.. days.Select(d => Cell(d + shift))]).Cells;
            }
        }
        var names = named.Listed?.Names ?? named.Categories;
        if (named.OuterCategories is not { Count: > 0 } outer)
            return Column("", [.. names.Select(n => Cell(n))]).Cells;
        // Several levels stand in a cell one after the other, the outermost first; one that goes on is left empty.
        return Column("", [.. Enumerable.Range(0, Math.Max(names.Count, outer.Max(o => o.Count))).Select(i =>
            Cell(looks.Category(named, i), [.. outer.AsEnumerable().Reverse().Select(level => level.ElementAtOrDefault(i) ?? ""), names.ElementAtOrDefault(i) ?? ""]))]).Cells;
    }

    // ---------------------------------------------------------------- the chart

    static string Class(ChartGroup group) => group switch
    {
        { Type: "stockChart" } => "chart:stock",
        { IsBar: true } => "chart:bar",
        { IsArea: true } => "chart:area",
        { Type: "doughnutChart" } => "chart:ring",
        { IsPie: true } => "chart:circle",
        { IsBubble: true } => "chart:bubble",
        { IsScatter: true } => "chart:scatter",
        // Office crashes on the class of filled nets the standard has: those are nets with a filling.
        { IsRadar: true } => "chart:radar",
        { IsSurface: true } => "chart:surface",
        _ => "chart:line",
    };

    /// <summary>Whether the chart is a scene in depth; so is a surface seen from straight above, its map.</summary>
    bool Deep => model.Groups.Exists(g => g.IsSurface || g.Type.Contains("3D", StringComparison.Ordinal));

    XElement Chart(IEnumerable<XElement> shapes)
    {
        var groups = model.Groups.Where(g => g.Series.Count > 0).ToList();
        if (groups.Count == 0)
            groups = model.Groups;
        var lead = groups.Find(g => g.Type == "stockChart") ?? groups.Find(g => g.IsBar) ?? groups.FirstOrDefault();
        var round = lead?.IsPie == true;
        // The axes of the first group are the first ones.
        var first = model.Groups.FirstOrDefault(g => !g.IsPie)?.AxisIds ?? [];
        bool Second(ChartGroup group) => !group.IsPie && group.AxisIds.Count > 0 && !group.AxisIds.Exists(first.Contains);

        XObject[] whole = lead == null ? [] : [.. Whole(lead, groups)];
        var said = new XElement(H("chart"), new XAttribute(OdfNs.Svg + "width", OdfUnits.PointText(looks.Size.Width)), new XAttribute(OdfNs.Svg + "height", OdfUnits.PointText(looks.Size.Height)),
            new XAttribute(OdfNs.XLink + "href", "."), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(H("class"), lead == null ? "chart:bar" : Class(lead)), Style(whole, Painted(looks.Ground), looks.Usual));
        if (lead is { Type: "ofPieChart", Series: [var split, ..] })
            said.Add(Split(lead, split));
        if (model.Says(model.ChartSpace, "roundedCorners", missing: false))
            said.Add(new XAttribute(Ns.C + "roundedCorners", 1));
        if (looks.Title is { } title)
            said.Add(Title("title", title, model.Title, 0));
        if (model.Legend is { } legend)
            said.Add(Legend(legend));
        said.Add(shapes);

        var plot = new XElement(H("plot-area"), Style(whole, []), new XAttribute(H("data-source-has-labels"), "both"), Places());
        if (Deep)
            plot.Add(View(round));
        if (looks.Layout is { Inner: true } inner && !Deep)
            plot.Add(new XElement(OdfNs.ChartOoo + "coordinate-region", Box(inner.X, inner.Y, inner.W, inner.H)));
        if (round)
        {
            Names(null);
            // A pie goes with the clock where its axis of values is turned round.
            var names = table.Count > 0 && groups.SelectMany(g => g.Series).Any(s => s.Categories.Count > 0) ? $"{Own}.$A$2:.$A${table[0].Cells.Count + 1}" : null;
            plot.Add(new XElement(H("axis"), Say("dimension", "x"), Say("name", "primary-x"), Style([Say("visible", false)], paint.Line(null, false)), names != null ? new XElement(H("categories"), new XAttribute(T("cell-range-address"), names)) : null),
                new XElement(H("axis"), Say("dimension", "y"), Say("name", "primary-y"), Style([Say("visible", false), Say("reverse-direction", lead?.Backwards != true)], paint.Line(null, false))));
        }
        else
        {
            foreach (var second in new[] { false, true })
            {
                var mine = groups.Where(g => Second(g) == second).ToList();
                if (mine.Count == 0 && second)
                    break;
                plot.Add(Axes(mine.Count > 0 ? mine : groups, second));
            }
        }
        var series = groups.SelectMany(g => Ordered(g).Select(s => (Group: g, Series: s))).ToList();
        // Areas one behind the other stand here from the front to the back.
        if (lead is { Stacked: false } && !Deep && series.Count(s => s.Group.IsArea) > 1)
        {
            var (from, to) = (series.FindIndex(s => s.Group.IsArea), series.FindLastIndex(s => s.Group.IsArea));
            series.Reverse(from, to - from + 1);
        }
        plot.Add(series.Select(s => Series(s.Group, s.Series, Second(s.Group), lead!)));
        if (groups.Find(g => g.Type == "stockChart") is { } stock)
            plot.Add(Stock(stock));
        if (!round)
        {
            plot.Add(new XElement(H("wall"), Deep ? Thick("backWall") : null, Style([], Painted(Deep ? looks.Wall("backWall") : looks.Plot))));
            if (Deep)
                plot.Add(new XElement(H("floor"), Thick("floor"), Style([], Painted(looks.Wall("floor")))));
            if (model.PlotArea?.Element(Ns.C + "dTable") is { } beneath)
            {
                XAttribute Shown(string name, string of) => new(Loext(name), model.Says(beneath, of) ? "true" : "false");
                plot.Add(new XElement(Loext("data-table"), Style([Shown("show-horizontal-border", "showHorzBorder"), Shown("show-vertical-border", "showVertBorder"), Shown("show-outline", "showOutline"), Shown("show-keys", "showKeys")],
                    paint.Line(beneath.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") != null ? looks.Of(beneath).Line : looks.Thin(null), ends: false), looks.Letters(beneath, "dataTable"))));
            }
        }
        said.Add(plot, Table());
        return said;
    }

    /// <summary>The series of a group as OpenDocument wants them: those of a stock by the first price, the lowest, the highest and the last one.</summary>
    static IEnumerable<ChartSeries> Ordered(ChartGroup group) => group.Type != "stockChart" ? group.Series
        : group.Series switch { [var open, var high, var low, var close] => [open, low, high, close], [var high, var low, var close] => [low, high, close], var other => other };

    /// <summary>What the chart says of how it is drawn as a whole, after its leading group.</summary>
    IEnumerable<XObject> Whole(ChartGroup lead, List<ChartGroup> groups)
    {
        yield return Say("three-dimensional", Deep);
        if (Deep)
        {
            yield return Say("deep", lead.Grouping == "standard" && !lead.IsPie);
            yield return Say("right-angled-axes", looks.View.RightAngles);
            yield return Say("solid-type", Solid(ChartModel.Val(lead.Element, "shape")));
        }
        foreach (var how in Stacked(lead))
            yield return how;
        yield return Say("vertical", lead.Horizontal);
        yield return Say("connect-bars", lead.Element.Element(Ns.C + "serLines") != null && lead.IsBar);
        if (groups.Exists(g => g.HasLines))
        {
            var lines = groups.Where(g => g.HasLines).ToList();
            yield return Say("lines", lines.Exists(g => g.Series.Exists(s => looks.Outline(g, s, -1) is { Visible: true })));
            yield return Say("symbol-type", lines.Exists(g => g.Series.Exists(s => looks.Marker(g, s, -1) != null)) ? "automatic" : "none");
            yield return Say("interpolation", lines.TrueForAll(g => g.Series.TrueForAll(s => model.Says(s.Element, "smooth"))) ? "cubic-spline" : "none");
        }
        // Where a pie begins: one in depth is turned round for it.
        if (lead.IsPie && (Deep ? looks.View.Y : lead.FirstSliceAngle) % 360 is var start && start != 0)
            yield return Say("angle-offset", Whole((450 - start) % 360));
        if (lead.Type == "doughnutChart")
            yield return Say("hole-size", OdfUnits.PercentText(lead.HoleSize / 100));
        if (lead.Type == "stockChart")
            yield return Say("japanese-candle-stick", lead.Element.Element(Ns.C + "upDownBars") != null);
        yield return Say("include-hidden-cells", !model.Says(model.Chart, "plotVisOnly"));
        yield return Say("treat-empty-cells", ChartModel.Val(model.Chart, "dispBlanksAs") switch { "zero" => "use-zero", "span" => "ignore", _ => "leave-gap" });
        yield return Say("auto-position", looks.Layout == null);
        yield return Say("auto-size", looks.Layout == null);
    }

    /// <summary>A pie with a second one or a bar beside it: how many of the last points stand there; what is said of it otherwise only this engine knows.</summary>
    static IEnumerable<XAttribute> Split(ChartGroup group, ChartSeries series)
    {
        var beside = ChartRenderer.Looks.Beside(group, series);
        yield return new XAttribute(Loext(ChartModel.Val(group.Element, "ofPieType") == "bar" ? "sub-bar" : "sub-pie"), "true");
        yield return new XAttribute(Loext("split-position"), beside.Count);
        foreach (var name in new[] { "gapWidth", "secondPieSize" })
        {
            if (ChartModel.Val(group.Element, name) is { } value)
                yield return new XAttribute(Ns.C + name, value);
        }
        if (!beside.SetEquals(Enumerable.Range(series.Values.Count - beside.Count, beside.Count)))
            yield return new XAttribute(Ns.C + "custSplit", string.Join(' ', beside.Order()));
    }

    static XAttribute[] Stacked(ChartGroup group) => [Say("stacked", group is { Stacked: true, PercentStacked: false }), Say("percentage", group.PercentStacked)];

    static string Solid(string? shape) => shape switch { "cylinder" => "cylinder", "cone" or "coneToMax" => "cone", "pyramid" or "pyramidToMax" => "pyramid", _ => "cuboid" };

    static XAttribute[] Box(double x, double y, double? w, double? h) =>
        [.. new (string Name, double? Value)[] { ("x", x), ("y", y), ("width", w), ("height", h) }.Where(p => p.Value != null).Select(p => new XAttribute(OdfNs.Svg + p.Name, OdfUnits.PointText(p.Value!.Value)))];

    /// <summary>Where the box of the axes stands that somebody has laid out.</summary>
    XAttribute[] Places() => looks.Layout is var (x, y, w, h, _) ? Box(x, y, w, h) : [];

    XAttribute? Thick(string wall) => ChartModel.Number(model.Chart.Element(Ns.C + wall), "thickness") is > 0 and var thick ? new XAttribute(OdfNs.Svg + "width", OdfUnits.PointText(thick)) : null;

    /// <summary>From where a chart in depth is seen: the scene is turned, and looked at from the one place all programs do it from.</summary>
    XAttribute[] View(bool round)
    {
        var (x, y, right, perspective) = looks.View;
        // From straight above one cannot tell any more which way it is turned: not quite from there.
        if (Math.Abs(x) > 89.9 && !round)
            x = Math.Sign(x) * 89.9;
        var (sx, cx) = Math.SinCos((round ? x - 90 : x) * Math.PI / 180);
        var (sy, cy) = Math.SinCos(round ? 0 : y * Math.PI / 180);
        double[][] turn = [[cy, 0, -sy], [-sx * sy, cx, -sx * cy], [cx * sy, sx, cx * cy]];
        double[] up = [-0.0733876362771618, 0.984807599917971, -0.157379306090273], toward = [0.416199821709347, 0.173649045905254, 0.892537795986984];
        double[] across = [up[1] * toward[2] - up[2] * toward[1], up[2] * toward[0] - up[0] * toward[2], up[0] * toward[1] - up[1] * toward[0]];
        var matrix = Enumerable.Range(0, 9).Select(i => turn[0][i / 3] * across[i % 3] + turn[1][i / 3] * up[i % 3] + turn[2][i / 3] * toward[i % 3]);
        var far = right ? 31959 : 1 / (Math.Tan(perspective / 4 * Math.PI / 180) / 7792.208 + 1 / 200000.0);
        static string Point(params ReadOnlySpan<double> p) => $"({Real(p[0])} {Real(p[1])} {Real(p[2])})";
        XAttribute D(string name, string value) => new(OdfNs.Dr3d + name, value);
        return
        [
            D("transform", $"matrix ({string.Join(' ', matrix.Select(m => Real(Math.Round(m, 12))))} 0cm 0cm 0cm)"), D("vrp", Point(0.5518 * far, 0.3214 * far, 0.7696 * far)), D("vpn", Point(toward)), D("vup", Point(up)),
            D("projection", perspective == 0 && !right ? "parallel" : "perspective"), D("distance", "4.2cm"), D("focal-length", "8cm"),
        ];
    }

    // ---------------------------------------------------------------- texts

    /// <summary>A title: its words, in spans where they look otherwise than the first of them.</summary>
    XElement Title(string name, TextRenderer.Looks words, XElement? element, double otherwise)
    {
        var body = element?.Element(Ns.C + "tx")?.Element(Ns.C + "rich") ?? element?.Element(Ns.C + "txPr");
        var (turn, stacked) = ChartRenderer.Looks.Turn(body, otherwise);
        var paragraphs = words.Paragraphs().ToList();
        var letters = (paragraphs.Find(p => p.Speaks) ?? paragraphs[0]).First;
        var place = looks.Place(element);
        return new XElement(H(name), place is var (x, y, _, _) ? Box(x, y, null, null) : null, Style([Angle(turn), stacked ? new XAttribute(OdfNs.Style + "direction", "ttb") : null], Painted(looks.Of(element)), letters),
            Words(paragraphs, letters));
    }

    static XAttribute Angle(double turn) => new(OdfNs.Style + "rotation-angle", Whole(((-turn % 360) + 360) % 360));

    /// <summary>A text as the one paragraph a part of a chart may have.</summary>
    XElement Words(List<TextRenderer.ParagraphLook> paragraphs, TextRenderer.RunLook letters)
    {
        var usual = OdfTextWriter.Properties(letters);
        var result = new XElement(OdfNs.Text + "p");
        var spaced = true;
        foreach (var paragraph in paragraphs)
        {
            if (paragraph != paragraphs[0])
            {
                result.Add(new XElement(OdfNs.Text + "line-break"));
                spaced = true;
            }
            foreach (var part in paragraph.Holder.Elements())
            {
                if (part.Name.LocalName == "br")
                {
                    result.Add(new XElement(OdfNs.Text + "line-break"));
                    spaced = true;
                }
                if (part.Name.LocalName is not ("r" or "fld"))
                    continue;
                var said = OdfTextWriter.Written(part.Element(Ns.A + "t")?.Value ?? "", ref spaced);
                var look = OdfTextWriter.Properties(paragraph.Run(part.Element(Ns.A + "rPr")));
                result.Add(XNode.DeepEquals(look, usual) ? said : new XElement(OdfNs.Text + "span", new XAttribute(OdfNs.Text + "style-name", output.Pages.Style("text", look)), said));
            }
        }
        return result;
    }

    XElement Legend(XElement legend)
    {
        var side = ChartModel.Val(legend, "legendPos") switch { "l" => "start", "t" => "top", "b" => "bottom", "tr" => "top-end", _ => "end" };
        var result = new XElement(H("legend"), new XAttribute(H("legend-position"), side));
        if (looks.Place(legend) is var (x, y, w, h))
        {
            result.Add(Box(x, y, null, null));
            if (w is > 0 && h is > 0)
                result.Add(new XAttribute(OdfNs.Style + "legend-expansion", "custom"), new XAttribute(OdfNs.Style + "legend-expansion-aspect-ratio", Real(Math.Round(w.Value / h.Value, 6))),
                    new XAttribute(OdfNs.ChartOoo + "width", OdfUnits.PointText(w.Value)), new XAttribute(OdfNs.ChartOoo + "height", OdfUnits.PointText(h.Value)));
        }
        else if (side is "top" or "bottom")
            result.Add(new XAttribute(OdfNs.Style + "legend-expansion", "wide"));
        else
            result.Add(new XAttribute(OdfNs.Style + "legend-expansion", "high"));
        if (model.Says(legend, "overlay"))
            result.Add(new XAttribute(Loext("overlay"), "true"));
        result.Add(Style([], Painted(looks.Of(legend)), looks.Letters(legend, "legend")));
        return result;
    }

    // ---------------------------------------------------------------- axes

    IEnumerable<XElement> Axes(List<ChartGroup> groups, bool second)
    {
        var all = groups.SelectMany(g => g.AxisIds).Distinct().Select(model.Axis).OfType<ChartAxis>().ToList();
        var numbered = groups[0].IsScatter;
        var x = numbered ? all.Find(a => a.IsValue && a.Horizontal) ?? all.FirstOrDefault() : all.Find(a => a.Kind is "catAx" or "dateAx");
        var y = all.Find(a => a.IsValue && a != x);
        var names = second ? null : Names(x);
        yield return Axis("x", second, x, y, groups, numbered ? null : names);
        yield return Axis("y", second, y, x, groups, null);
        if (Deep && all.Find(a => a.Kind == "serAx") is { } z)
            yield return Axis("z", second, z, null, groups, null);
    }

    XElement Axis(string dimension, bool second, ChartAxis? axis, ChartAxis? other, List<ChartGroup> groups, string? names)
    {
        var said = new List<XObject?> { Say("visible", axis is { Deleted: false }) };
        XAttribute? format = null;
        var unit = 1.0;
        (string Text, TextRenderer.RunLook Letters)? units = null;
        if (axis != null)
        {
            if (axis.IsValue)
            {
                if (axis.Min is { } least)
                    said.Add(Say("minimum", Real(least)));
                if (axis.Max is { } most)
                    said.Add(Say("maximum", Real(most)));
                said.Add(Say("logarithmic", axis.LogBase != null));
                if (axis.MajorUnit is > 0 and var step)
                {
                    said.Add(Say("interval-major", Real(step)));
                    if (axis.MinorUnit is > 0 and var part)
                        said.Add(Say("interval-minor-divisor", Whole(Math.Max(1, step / part))));
                }
                unit = ChartRenderer.Looks.Divisor(axis);
                units = looks.Unit(axis);
            }
            else if (ChartModel.Number(axis.Element, "tickLblSkip") is > 1 and var skip)
                said.Add(Say("interval-major", Whole(skip)));
            said.Add(Say("reverse-direction", axis.Reversed));
            foreach (var (which, marks) in new[] { ("major", axis.MajorTickMark), ("minor", axis.MinorTickMark) })
                said.AddRange([Say($"tick-marks-{which}-inner", marks is "in" or "cross"), Say($"tick-marks-{which}-outer", marks is "out" or "cross")]);
            said.Add(Say("display-label", axis.TickLabelPosition != "none"));
            said.Add(Say("axis-label-position", axis.TickLabelPosition switch { "low" => "outside-start", "high" => "outside-end", _ => "near-axis" }));
            // Where it crosses the other one: at its zero, at one of its ends or at a number.
            said.Add(Say("axis-position", axis.CrossesAt is { } at ? Real(at) : axis.Crosses switch { "min" => "start", "max" => "end", _ => other is { IsValue: true } ? "0" : "start" }));
            var (turn, stacked) = ChartRenderer.Looks.Turn(axis.TxPr, -1000);
            if (turn > -360)
                said.Add(Angle(turn));
            if (stacked)
                said.Add(new XAttribute(OdfNs.Style + "direction", "ttb"));
            var code = looks.Format(axis);
            // Its cells say nothing of how their numbers are shown.
            // An axis of dates shows bare numbers as dates where nothing is said.
            var dated = dimension == "x" && axis.Kind == "dateAx" && code is null or "General";
            said.Add(Say("link-data-style-to-source", code is null or "General" && !dated));
            format = Format(dated ? "0" : unit == 1 || code != null && !NumberFormat.Parse(code).IsGeneral ? code : "0.0", unit: unit);
            // Categories stand between the ticks where the other axis says so: with bars they always do.
            if (dimension == "x" && names != null && other is { IsValue: true } && other.CrossBetween != "midCat" && !groups.Exists(g => g.IsBar))
                said.Add(new XAttribute(OdfNs.Loext + "major-origin", "0.5"));
        }
        if (dimension == "y" && groups.Find(g => g.IsBar) is { } bars)
        {
            said.Add(Say("gap-width", Whole(bars.GapWidth)));
            said.Add(Say("overlap", Whole(bars.Overlap)));
        }
        var result = new XElement(H("axis"), Say("dimension", dimension), dimension == "z" ? Say("name", "primary-z") : Say("name", (second ? "secondary-" : "primary-") + dimension));
        if (dimension == "x" && axis != null && names != null)
            result.Add(new XAttribute(OdfNs.ChartOoo + "axis-type", axis.Kind == "dateAx" ? "date" : "text"));
        result.Add(Style(said, axis == null ? paint.Line(null, false) : paint.Line(looks.Line(axis), ends: false),
            axis == null ? null : looks.Letters(axis.Element, axis.IsValue ? "valueAxis" : axis.Kind == "serAx" ? "seriesAxis" : "categoryAxis"), format));
        // What the format has no words for, for this engine.
        if (axis is { IsValue: true } && other != null && axis.CrossBetween == "midCat" && !groups[0].IsScatter)
            result.Add(new XAttribute(Ns.C + "crossBetween", "midCat"));
        if (axis?.LogBase is { } root && root != 10)
            result.Add(new XAttribute(Ns.C + "logBase", Real(root)));
        if (axis != null && unit != 1)
        {
            result.Add(ChartModel.Val(axis.Element.Element(Ns.C + "dispUnits")!, "builtInUnit") is { } known ? new XAttribute(Ns.C + "builtInUnit", known) : new XAttribute(Ns.C + "custUnit", Real(unit)),
                new XAttribute(Ns.C + "formatCode", looks.Format(axis) ?? "General"), units != null ? new XAttribute(Ns.C + "dispUnitsLbl", 1) : null);
        }
        if (axis?.Kind == "dateAx")
            result.Add(DateScale(axis));
        if (axis != null && looks.TitleOf(axis) is { } title)
            result.Add(Title("title", title, axis.Title, axis.Horizontal ? 0 : -90));
        else if (units is var (words, letters))
            // The unit the numbers are counted in is the title of an axis that has none.
            result.Add(new XElement(H("title"), new XAttribute(Ns.C + "dispUnitsLbl", 1), Style([Angle(axis!.Horizontal ? 0 : -90)], [], letters), Paragraph(words)));
        if (names != null)
            result.Add(new XElement(H("categories"), new XAttribute(T("cell-range-address"), names)));
        foreach (var (kind, grid) in new[] { ("major", axis?.MajorGridlines), ("minor", axis?.MinorGridlines) })
        {
            if (grid != null)
                result.Add(new XElement(H("grid"), Say("class", kind), Style([], paint.Line(looks.Grid(grid), ends: false))));
        }
        return result;
    }

    XElement DateScale(ChartAxis axis)
    {
        var result = new XElement(OdfNs.ChartOoo + "date-scale");
        if (ChartModel.Val(axis.Element, "baseTimeUnit") is { } unit)
            result.Add(Say("base-time-unit", unit));
        foreach (var which in new[] { "major", "minor" })
        {
            if (ChartModel.Number(axis.Element, which + "Unit") is > 0 and var step)
                result.Add(Say(which + "-interval-value", Real(step)), Say(which + "-interval-unit", ChartModel.Val(axis.Element, which + "TimeUnit") ?? ChartModel.Val(axis.Element, "baseTimeUnit") ?? "days"));
        }
        return result;
    }

    // ---------------------------------------------------------------- series

    /// <summary>What a look of points says of their paint: lines with their marks, or areas with their edges.</summary>
    IEnumerable<XAttribute> Drawn(ChartGroup group, ChartSeries series, int point, ChartRenderer.MarkerLook? marker)
    {
        var (fill, line) = looks.Inverted(group, series, point) ?? (looks.Fill(group, series, point), looks.Outline(group, series, point));
        if (!group.HasLines)
        {
            var painted = paint.Fill(fill, 100, 100).ToList();
            // Pictures that are piled up in a bar instead of being drawn out over it.
            if (fill is PictureFill && Pile(series) is "stack" or "stackScale" && painted.Find(a => a.Name == OdfNs.Style + "repeat") is { } repeat)
                repeat.Value = "repeat";
            return [.. painted, .. paint.Line(line, ends: false)];
        }
        // A mark has one color: that of its filling, or of its edge where it is empty.
        var color = marker == null ? null : Fill.MainColor(marker.Fill) is { A: > 0 } inner && marker.Symbol is not ("x" or "plus" or "star") ? inner : Fill.MainColor(marker.Line is { Visible: true } edge ? edge.Fill : line?.Fill ?? marker.Fill);
        color ??= Fill.MainColor(line?.Fill ?? fill);
        return [new XAttribute(OdfNs.Draw + "fill", "none"), .. color is { } mark ? new[] { new XAttribute(OdfNs.Draw + "fill-color", mark.ToHex()) } : [], .. paint.Line(line, ends: false)];
    }

    static string? Pile(ChartSeries series) => series.Element.Element(Ns.C + "pictureOptions") is { } options ? ChartModel.Val(options, "pictureFormat") : null;

    IEnumerable<XObject> Marks(ChartRenderer.MarkerLook? marker)
    {
        if (marker == null)
            return [Say("symbol-type", "none")];
        var size = OdfUnits.PointText(marker.Size);
        XObject[] measure = [Say("symbol-width", size), Say("symbol-height", size)];
        if (marker.Symbol == "picture")
        {
            return marker.Fill is PictureFill picture && Rendering.Pictures.Get(picture.Image) is var (_, bytes)
                ? [Say("symbol-type", "image"), .. measure, new XElement(H("symbol-image"), OdfOutput.Link(output.Picture(bytes)))] : [Say("symbol-type", "none")];
        }
        return
        [
            Say("symbol-type", "named-symbol"),
            Say("symbol-name", ChartRemarks.Read(marker.Element, "symbol") ?? marker.Symbol switch
            {
                "square" => "square", "diamond" => "diamond", "triangle" => "arrow-up", "x" => "x", "plus" => "plus", "star" => "asterisk", "dash" or "dot" => "horizontal-bar", _ => "circle",
            }), .. measure,
        ];
    }

    /// <summary>What the labels of points say: their parts, place and frame.</summary>
    static IEnumerable<XObject> Labels(ChartGroup group, ChartRenderer.LabelLook? label)
    {
        if (label == null)
            return [Say("data-label-number", "none"), Say("data-label-text", false), Say("data-label-symbol", false), Say("data-label-series", false)];
        var result = new List<XObject>
        {
            Say("data-label-number", (label.Value || label.Bubble, label.Percent) switch { (true, true) => "value-and-percentage", (true, _) => "value", (_, true) => "percentage", _ => "none" }),
            Say("data-label-text", label.Category), Say("data-label-symbol", label.Key), Say("data-label-series", label.Series), new XAttribute(Loext("data-label-series"), label.Series ? "true" : "false"),
        };
        // Where nothing is said each kind of chart has its own place for them, which other programs do not know.
        if ((label.Position ?? (group.IsPie ? group.Type == "doughnutChart" ? null : "bestFit" : group.IsScatter || group.IsLine ? "r" : group.IsBar ? group.Stacked ? "ctr" : "outEnd" : null)) switch
            {
                "ctr" => "center", "inEnd" => "inside", "inBase" => "near-origin", "outEnd" => "outside", "t" => "top", "b" => "bottom", "l" => "left", "r" => "right", "bestFit" => "avoid-overlap", _ => null,
            } is { } position)
            result.Add(Say("label-position", position));
        if (label.Turn != 0 || label.Stacked)
            result.Add(Angle(label.Turn));
        if (label.Stacked)
            result.Add(new XAttribute(OdfNs.Style + "direction", "ttb"));
        if (label.Line is { Visible: true } line && Fill.MainColor(line.Fill) is { } color)
            result.AddRange([new XAttribute(Loext("label-stroke"), "solid"), new XAttribute(Loext("label-stroke-width"), OdfUnits.PointText(line.WidthEmu / OdfUnits.EmuPerPoint)), new XAttribute(Loext("label-stroke-color"), color.ToHex())]);
        result.Add(new XElement(H("label-separator"), Paragraph(label.Separator)));
        return result;
    }

    /// <summary>The formats of the numbers labels show: of values, and of shares.</summary>
    XAttribute?[] Formats(ChartRenderer.LabelLook? label, string usual) =>
        [Format(label is { Format: { } own } && (label.Value || !label.Percent) ? own : usual), label is { Percent: true } ? Format(label is { Value: false, Format: { } share } ? share : "0%", "percentage-data-style-name") : null];

    /// <summary>How a series or one of its points looks (−1 for the series).</summary>
    XAttribute Look(ChartGroup group, ChartSeries series, int point, ChartGroup lead, ChartRenderer.LabelLook? label)
    {
        var said = new List<XObject?>();
        ChartRenderer.MarkerLook? marker = null;
        if (group.HasLines)
        {
            marker = looks.Marker(group, series, point);
            said.AddRange(Marks(marker));
            if (point < 0 && !group.IsRadar)
                said.Add(Say("interpolation", model.Says(series.Element, "smooth") ? "cubic-spline" : "none"));
        }
        if (point < 0 && group != lead)
        {
            said.AddRange(Stacked(group));
            if (group.IsBar)
                said.Add(Say("vertical", group.Horizontal));
        }
        if (group.IsPie && ((point >= 0 && series.Points.TryGetValue(point, out var slice) ? ChartModel.Number(slice, "explosion") : null) ?? ChartModel.Number(series.Element, "explosion")) is > 0 and var apart)
            said.Add(Say("pie-offset", Whole(apart)));
        if (Deep && group.IsBar)
            said.Add(Say("solid-type", Solid(ChartModel.Val(series.Element, "shape") ?? ChartModel.Val(group.Element, "shape"))));
        if (point < 0 && group.IsBar && Pile(series) is { } pile && pile != "stretch")
            said.AddRange([new XAttribute(Ns.C + "pictureFormat", pile), ChartModel.Val(series.Element.Element(Ns.C + "pictureOptions")!, "pictureStackUnit") is { } many ? new XAttribute(Ns.C + "pictureStackUnit", many) : null]);
        said.AddRange(Labels(group, label));
        if (point < 0 && label != null && series.Element.Element(Ns.C + "dLbls") is { } labels)
            said.Add(new XAttribute(Loext("custom-leader-lines"), labels.Descendants().Any(e => e.Name.LocalName == "showLeaderLines" && e.Str("val") is null or "1" or "true") ? "true" : "false"));
        said.Add(Say("link-data-style-to-source", label?.Format == null));
        return Style(said, Drawn(group, series, point, marker), label?.Letters, Formats(label, series.FormatAt(Math.Max(point, 0))));
    }

    XElement Series(ChartGroup group, ChartSeries series, bool second, ChartGroup lead)
    {
        var values = series.Listed?.Values ?? series.Values;
        var name = series.Name;
        string? places = null, sizes = null;
        if (group.IsScatter)
            places = Column("X", [.. (series.XValues.Count > 0 ? series.XValues : [.. Enumerable.Range(1, values.Count).Select(i => (double?)i)]).Select(Cell)], shared: true).Cells;
        var (cells, head) = Column(name, [.. values.Select(Cell)]);
        if (group.IsBubble)
            sizes = Column(name, [.. series.BubbleSizes.Select(Cell)]).Cells;
        var label = looks.Label(group, series, -1);
        var style = Look(group, series, -1, lead, label);
        var result = new XElement(H("series"), new XAttribute(H("values-cell-range-address"), sizes ?? cells), new XAttribute(H("label-cell-address"), head), new XAttribute(H("class"), Class(group)),
            new XAttribute(H("attached-axis"), second ? "secondary-y" : "primary-y"), style);
        var hidden = model.Legend?.Elements(Ns.C + "legendEntry").Where(e => model.Says(e, "delete", missing: false)).Select(e => e.Element(Ns.C + "idx").Int("val") ?? -1).ToHashSet() ?? [];
        var varied = ChartRenderer.Looks.Varied(group);
        if (!varied && hidden.Contains(series.Index))
            result.Add(new XAttribute(Loext("hide-legend"), "true"));
        // The sizes of bubbles are their values; where they stand comes with the place upward first.
        if (sizes != null)
            result.Add(new XElement(H("domain"), new XAttribute(T("cell-range-address"), cells)));
        if (places != null)
            result.Add(new XElement(H("domain"), new XAttribute(T("cell-range-address"), places)));
        result.Add(series.Element.Elements(Ns.C + "trendline").Select(t => Trend(t, group, series)));
        foreach (var across in group.IsScatter ? new[] { false, true } : [false])
        {
            if (!group.IsPie && !group.IsRadar && !group.IsSurface && ChartRenderer.Looks.Bars(group, series, across) is { } bars)
                result.Add(Errors(bars, group, series, across));
        }
        result.Add(group.IsSurface ? series == group.Series[0] ? looks.Steps(group).Select(s => new XElement(H("data-point"), Style([], Painted(s)))) : [] : Points(group, series, lead, varied, style.Value, values.Count, hidden));
        return result;
    }

    /// <summary>Where a point of a series stands among those the engine has of it: an axis of dates has a place for every day.</summary>
    Func<int, int> Placed(ChartGroup group, ChartSeries series)
    {
        if (group.DatePlace is not { } place || series.Listed == null)
            return i => i;
        var days = ChartModel.Numbers(model.Groups.SelectMany(g => g.Series).Select(s => s.Element.Element(Ns.C + "cat")).FirstOrDefault(c => c != null)).Values;
        return i => i < days.Count && days[i] is { } day ? place(day) : i;
    }

    /// <summary>The points of a series, those that look like it as many at once.</summary>
    IEnumerable<XElement> Points(ChartGroup group, ChartSeries series, ChartGroup lead, bool varied, string usual, int count, HashSet<int> hidden)
    {
        var own = new HashSet<int>(series.Points.Keys);
        own.UnionWith(series.Labels.Own.Keys);
        if (series.LabelTexts.Count > 0 && looks.Label(group, series, -1) is { })
            own.UnionWith(series.LabelTexts.Keys.Select(k => int.TryParse(k, NumberStyles.None, CultureInfo.InvariantCulture, out var i) ? i : -1));
        var made = new List<(string? Style, XElement? Label, XAttribute[]? Shift, bool Hidden, int Times)>();
        var placed = Placed(group, series);
        // The slice that stands for those beside a pie comes after them all.
        for (var at = 0; at < count + (group.Type == "ofPieChart" ? 1 : 0); at++)
        {
            string? style = null;
            XElement? words = null;
            XAttribute[]? shift = null;
            var i = placed(at);
            if (varied || own.Contains(i) || looks.Inverted(group, series, i) != null)
            {
                var label = looks.Label(group, series, i);
                style = Look(group, series, i, lead, label).Value;
                if (style == usual && !group.IsPie)
                    style = null;
                if (label is { Own: { } rich })
                    words = new XElement(H("data-label"), Words([.. rich.Paragraphs()], label.Letters));
                else if (label is { Words: { Length: > 0 } text })
                    words = new XElement(H("data-label"), Paragraph(text));
                // How far its label is moved from its place, in shares of the chart.
                if (label != null && series.Labels.Own.GetValueOrDefault(i)?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout") is { } moved && (ChartModel.Number(moved, "x"), ChartModel.Number(moved, "y")) is var (x, y) && (x ?? y) != null)
                    shift = [new XAttribute(Loext("custom-label-pos-x"), Real(x ?? 0)), new XAttribute(Loext("custom-label-pos-y"), Real(y ?? 0))];
            }
            var gone = varied && hidden.Contains(i);
            if (made.Count > 0 && made[^1] is { Label: null, Shift: null } last && words == null && shift == null && last.Style == style && last.Hidden == gone)
                made[^1] = last with { Times = last.Times + 1 };
            else
                made.Add((style, words, shift, gone, 1));
        }
        return made.Select(p => new XElement(H("data-point"), p.Style != null ? new XAttribute(H("style-name"), p.Style) : null, p.Times > 1 ? new XAttribute(H("repeated"), p.Times) : null,
            p.Hidden ? new XAttribute(Loext("hide-legend"), "true") : null, p.Shift, p.Label));
    }

    XElement Trend(XElement trendline, ChartGroup group, ChartSeries series)
    {
        var kind = ChartModel.Val(trendline, "trendlineType") switch { "log" => "logarithmic", "exp" => "exponential", "power" => "power", "poly" => "polynomial", "movingAvg" => "moving-average", _ => "linear" };
        var said = new List<XObject?> { Say("regression-type", kind) };
        // The standard has names for some of them now that LibreOffice had before; it reads both.
        void Add(string name, string value) => said.AddRange([Say(name, value), new XAttribute(Loext(name), value)]);
        if (trendline.Element(Ns.C + "name")?.Value is { Length: > 0 } name)
            Add("regression-name", name);
        if (kind == "polynomial")
            Add("regression-max-degree", Whole(ChartModel.Number(trendline, "order") ?? 2));
        if (kind == "moving-average")
            Add("regression-period", Whole(ChartModel.Number(trendline, "period") ?? 2));
        if (ChartModel.Number(trendline, "forward") is > 0 and var forward)
            Add("regression-extrapolate-forward", Real(forward));
        if (ChartModel.Number(trendline, "backward") is > 0 and var backward)
            Add("regression-extrapolate-backward", Real(backward));
        if (ChartModel.Number(trendline, "intercept") is { } start)
        {
            Add("regression-force-intercept", "true");
            Add("regression-intercept-value", Real(start));
        }
        var (equation, squared) = (model.Says(trendline, "dispEq"), model.Says(trendline, "dispRSqr"));
        XElement? words = null;
        if (equation || squared)
        {
            var label = trendline.Element(Ns.C + "trendlineLbl");
            var code = label?.Element(Ns.C + "numFmt") is { } format && format.Bool("sourceLinked") != true ? format.Str("formatCode") : null;
            words = new XElement(H("equation"), Say("display-equation", equation), Say("display-r-square", squared),
                Style([], Painted(looks.Of(label)), looks.Letters(label, "trendlineLabel"), Format(code is "General" ? null : code)));
        }
        return new XElement(H("regression-curve"), Style(said, paint.Line(looks.Trend(trendline, group, series), ends: false)), words);
    }

    XElement Errors(XElement bars, ChartGroup group, ChartSeries series, bool across)
    {
        var type = ChartModel.Val(bars, "errBarType") ?? "both";
        var said = new List<XObject?> { Say("error-upper-indicator", type is "both" or "plus"), Say("error-lower-indicator", type is "both" or "minus") };
        var amount = ChartModel.Number(bars, "val") ?? 1;
        switch (ChartModel.Val(bars, "errValType"))
        {
            case "percentage":
                said.AddRange([Say("error-category", "percentage"), Say("error-percentage", Real(amount))]);
                break;
            case "stdDev":
                said.Add(Say("error-category", "standard-deviation"));
                break;
            case "stdErr":
                said.Add(Say("error-category", "standard-error"));
                break;
            case "cust":
                said.Add(Say("error-category", "cell-range"));
                foreach (var (part, name) in new[] { ("plus", "error-upper-range"), ("minus", "error-lower-range") })
                {
                    if (bars.Element(Ns.C + part) is { } given)
                        said.Add(Say(name, Column(part == "plus" ? "+" : "−", [.. ChartModel.Numbers(given).Values.Select(Cell)], shared: true).Cells));
                }
                break;
            default:
                said.AddRange([Say("error-category", "constant"), Say("error-upper-limit", Real(amount)), Say("error-lower-limit", Real(amount))]);
                break;
        }
        return new XElement(H("error-indicator"), Say("dimension", across ? "x" : "y"), Style(said, paint.Line(looks.Thin(bars), ends: false)));
    }

    /// <summary>The marks of a stock's days that ended higher or lower than they began, and the line from the lowest to the highest price.</summary>
    IEnumerable<XElement> Stock(ChartGroup group)
    {
        if (group.Element.Element(Ns.C + "upDownBars") is { } bars)
        {
            foreach (var (part, name, color) in new[] { ("upBars", "stock-gain-marker", RgbColor.White), ("downBars", "stock-loss-marker", RgbColor.Black) })
            {
                var holder = bars.Element(Ns.C + part);
                var fill = FillReader.FindFill(holder?.Element(Ns.C + "spPr")) is { } said ? looks.Read(said) : new SolidFill(color);
                yield return new XElement(H(name), Style([], Painted((fill, looks.Thin(holder)))));
            }
        }
        yield return new XElement(H("stock-range-line"), Style([], paint.Line(group.Element.Element(Ns.C + "hiLowLines") is { } span ? looks.Thin(span) : null, ends: false)));
    }
}
