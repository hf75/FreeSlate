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
/// stand in a table within it or, on a sheet, in the cells of the workbook, and every look is said as the engine draws it.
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

    /// <summary>The addresses of the cells a reference of Office names; null for a chart whose numbers are its own.</summary>
    readonly Func<string, string?>? sheets;

    /// <summary>
    /// The pivot table a chart shows. Its cells hold more than the chart does, their totals, so that the chart brings its numbers itself,
    /// as Excel writes it; LibreOffice takes them from the table that is named (measured).
    /// </summary>
    readonly string? pivot;

    /// <summary>
    /// Whether only some of the numbers and names come from cells. LibreOffice shows of such a chart what stands in its own table and
    /// nothing else (measured), so that all of it stands there; where it comes from is told to this engine beside it.
    /// </summary>
    readonly bool apart;

    OdfChartWriter(OdfOutput output, ChartRenderer.Looks looks, CultureInfo culture, Func<string, string?>? sheets)
    {
        (this.output, this.looks, model, paint) = (output, looks, looks.Model, new OdfPaintWriter(output));
        // One none of whose series shows cells is like those of texts and slides.
        this.sheets = sheets != null && model.AllSeries.Any(s => Formula(ValuesOf(s)) is { } formula && sheets(formula) != null) ? sheets : null;
        pivot = this.sheets != null && model.ChartSpace.Element(Ns.C + "pivotSource")?.Element(Ns.C + "name")?.Value is { Length: > 0 } source ? source[(source.LastIndexOf('!') + 1)..] : null;
        this.culture = Culture.Get(culture.Name.Length > 0 ? culture.Name : "en-US");
        numbers = new OdsNumberStyles(data, this.culture, Workbook.Create("1").Styles);
        apart = Mixed();
    }

    /// <summary>The chart as the package of a document.</summary>
    /// <param name="shapes">Writes the shapes that lie on it.</param>
    /// <param name="sheets">For a chart on a sheet the addresses of the cells a reference names; null where it names none of the workbook.</param>
    public static byte[] Write(ChartRenderer.Looks looks, CultureInfo culture, int depth, Func<OdfOutput, IEnumerable<XElement>?>? shapes = null, XElement? meta = null, string? password = null, Func<string, string?>? sheets = null)
    {
        var output = new OdfOutput(MediaType, depth);
        var writer = new OdfChartWriter(output, looks, culture, sheets);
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

    // ---------------------------------------------------------------- the cells of a workbook

    static XElement? ValuesOf(ChartSeries series) => series.Element.Element(Ns.C + "val") ?? series.Element.Element(Ns.C + "yVal");

    static string? Formula(XElement? part) => part?.Descendants(Ns.C + "f").FirstOrDefault()?.Value is { Length: > 0 } formula ? formula : null;

    /// <summary>The addresses of the cells a part of a chart takes from a workbook; null for one that does not.</summary>
    string? Source(XElement? part) => apart ? null : Told(part);

    string? Told(XElement? part) => sheets != null && pivot == null && Formula(part) is { } formula ? sheets(formula) : null;

    /// <summary>Where numbers come from that stand in the chart's own table beside others: what this engine reads instead of the attribute of that name.</summary>
    XAttribute? From(string name, XElement? part) => apart && Told(part) is { } cells ? new XAttribute(Ns.C + name, cells) : null;

    /// <summary>What error bars of one's own go up and down by where that is the same for all points: a list of a single number.</summary>
    (double Up, double Down)? Constant(XElement bars)
    {
        double? One(string side) => bars.Element(Ns.C + side) is not { } given ? 0 : Told(given) == null && ChartModel.Numbers(given).Values is [{ } only] ? only : null;
        return One("plus") is { } up && One("minus") is { } down ? (up, down) : null;
    }

    bool Mixed()
    {
        var (there, here) = (false, false);
        void See(XElement? part, bool needed)
        {
            if (Told(part) != null)
                there = true;
            else
                here |= needed;
        }
        foreach (var group in model.Groups)
        {
            foreach (var series in group.Series)
            {
                See(ValuesOf(series), true);
                if (group.IsScatter)
                    See(series.Element.Element(Ns.C + "xVal"), group.Series.Exists(s => s.XValues.Count > 0));
                if (group.IsBubble)
                    See(series.Element.Element(Ns.C + "bubbleSize"), true);
                foreach (var bars in series.Element.Elements(Ns.C + "errBars").Where(b => ChartModel.Val(b, "errValType") == "cust" && Constant(b) == null))
                {
                    See(bars.Element(Ns.C + "plus"), bars.Element(Ns.C + "plus") != null);
                    See(bars.Element(Ns.C + "minus"), bars.Element(Ns.C + "minus") != null);
                }
            }
        }
        var named = model.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).ToList();
        here |= !named.Exists(s => Told(s.Element.Element(Ns.C + "cat")) != null) && named.Exists(s => s.Categories.Count > 0 || s.CategoryNumbers.Count > 0 || s.Listed != null);
        return there && here;
    }

    // ---------------------------------------------------------------- the table

    static XElement Cell(double? number) => number is { } value && double.IsFinite(value)
        ? new XElement(T("table-cell"), new XAttribute(OdfNs.Office + "value-type", "float"), new XAttribute(OdfNs.Office + "value", Real(value)), new XElement(OdfNs.Text + "p", Real(value)))
        : new XElement(T("table-cell"));

    static XElement Cell(string words, List<string>? levels = null) => new(T("table-cell"), words.Length > 0 ? new XAttribute(OdfNs.Office + "value-type", "string") : null, Paragraph(words),
        levels != null ? new XElement(OdfNs.Text + "list", levels.Select(l => new XElement(OdfNs.Text + "list-item", Paragraph(l)))) : null);

    /// <summary>A number that has another format than the others beside it, for this engine; a program that knows the cells takes it from them.</summary>
    static XElement Formed(XElement cell, string format, string usual)
    {
        if (format != usual)
            cell.Add(new XAttribute(Ns.C + "formatCode", format));
        return cell;
    }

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

    XElement? Table()
    {
        if (table.Count == 0)
            return null;
        var rows = table.Max(c => c.Cells.Count);
        return new XElement(T("table"), new XAttribute(T("name"), Own),
            new XElement(T("table-header-columns"), new XElement(T("table-column"))),
            table.Count > 1 ? new XElement(T("table-columns"), new XElement(T("table-column"), table.Count > 2 ? new XAttribute(T("number-columns-repeated"), table.Count - 1) : null)) : null,
            new XElement(T("table-header-rows"), new XElement(T("table-row"), table.Select(c => c.Head))),
            new XElement(T("table-rows"), Enumerable.Range(0, rows).Select(row => new XElement(T("table-row"), table.Select(c => row < c.Cells.Count ? c.Cells[row] : Cell((double?)null))))));
    }

    static bool Named(ChartSeries series) => series.Categories.Count > 0 || series.CategoryNumbers.Count > 0 || series.Listed != null;

    /// <summary>Where the names at the first axes stand.</summary>
    string? shared;

    /// <summary>The series whose names stand at the second axes where these are others than those of the first; null where they are the same.</summary>
    ChartSeries? Otherwise(List<ChartGroup> groups)
    {
        var first = model.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).FirstOrDefault(Named);
        return groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).FirstOrDefault(Named) is { } mine && first != null && mine != first && !Same() ? mine : null;

        bool Same()
        {
            var (own, other) = (mine!.Element.Element(Ns.C + "cat"), first!.Element.Element(Ns.C + "cat"));
            return Formula(own) is { } cells && Formula(other) is { } those ? cells == those : mine.Categories.SequenceEqual(first.Categories) && mine.OuterCategories.Count == first.OuterCategories.Count;
        }
    }

    /// <summary>The first column: the names of the points, which all series share.</summary>
    /// <returns>Its address where the chart has names, else null.</returns>
    string? Names(ChartAxis? axis)
    {
        if (sheets != null && model.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).Select(s => Source(s.Element.Element(Ns.C + "cat"))).FirstOrDefault(c => c != null) is { } there)
            return there;
        var count = model.AllSeries.Select(s => (s.Listed?.Values ?? s.Values).Count).DefaultIfEmpty(0).Max();
        var named = model.Groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).FirstOrDefault(Named);
        if (named == null)
        {
            if (sheets != null)
                return null;
            Column("", [.. Enumerable.Range(1, Math.Max(count, 1)).Select(i => Cell(i.ToString(CultureInfo.InvariantCulture)))]);
            return null;
        }
        return Names(axis, named);
    }

    string Names(ChartAxis? axis, ChartSeries named)
    {
        if (Days(axis) || named.CategoryNumbers.Count > 0)
        {
            var (days, format) = ChartModel.Numbers(named.Element.Element(Ns.C + "cat"));
            if (days.Exists(d => d != null))
            {
                // Files that count from 1904 name days that stand elsewhere here.
                var shift = model.Date1904 && NumberFormat.Parse(axis?.OwnFormat ?? format).IsDateTime ? ChartModel.From1904 : 0;
                // LibreOffice takes numbers for days: those that are only names, such as years, stand as words, and for this engine as numbers too.
                if (!Days(axis))
                {
                    return Column("", [.. days.Select((d, i) => Formed(d == null || looks.Category(named, i) is not { Length: > 0 } shown ? Cell(d + shift) : Counted(Cell(shown), d.Value + shift),
                        named.CategoryFormats.GetValueOrDefault(i) ?? named.CategoryFormatCode, named.CategoryFormatCode))]).Cells;
                }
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

    /// <summary>Whether an axis counts days.</summary>
    bool Days(ChartAxis? axis) => axis != null && model.Groups.Exists(g => model.CountsDays(axis, g));

    /// <summary>Whether a group is of rings. In a chart of rings they call themselves circles, or LibreOffice draws nothing (measured).</summary>
    static bool Ringed(ChartGroup group) => group.Type == "doughnutChart";

    /// <summary>Whether the chart is a scene in depth; so is a surface seen from straight above, its map.</summary>
    bool Deep => model.Groups.Exists(g => g.IsSurface || g.Type.Contains("3D", StringComparison.Ordinal));

    XElement Chart(IEnumerable<XElement> shapes)
    {
        var groups = model.Groups.Where(g => g.Series.Count > 0).ToList();
        if (groups.Count == 0)
            groups = model.Groups;
        // What is said of being stacked goes for the kind of the first series alone in LibreOffice: a stacked one leads, columns before others.
        var lead = groups.Find(g => g.Type == "stockChart") ?? groups.Find(g => g is { IsBar: true, Stacked: true }) ?? groups.Find(g => g is { IsPie: false, Stacked: true }) ?? groups.Find(g => g.IsBar) ?? groups.Find(g => !g.IsPie) ?? groups.FirstOrDefault();
        var round = lead?.IsPie == true;
        // The first axes are those the file lists before the others, whichever group comes first (measured in Excel).
        var first = (model.Groups.Find(g => !g.IsPie && model.Axes.Count > 0 && g.AxisIds.Contains(model.Axes[0].Id)) ?? model.Groups.Find(g => !g.IsPie))?.AxisIds ?? [];
        // Pies among others stand on the second ones, which only say that they are there (measured: what Excel writes into .ods).
        bool Second(ChartGroup group) => group.IsPie ? !round : group.AxisIds.Count > 0 && !group.AxisIds.Exists(first.Contains);

        XObject[] whole = lead == null ? [] : [.. Whole(lead, groups)];
        var said = new XElement(H("chart"), new XAttribute(OdfNs.Svg + "width", OdfUnits.PointText(looks.Size.Width)), new XAttribute(OdfNs.Svg + "height", OdfUnits.PointText(looks.Size.Height)),
            new XAttribute(OdfNs.XLink + "href", sheets != null && !apart ? ".." : "."), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(H("class"), lead == null ? "chart:bar" : Class(lead)), Style(whole, Painted(looks.Ground), looks.Usual));
        if (lead is { Type: "ofPieChart", Series: [var split, ..] })
            said.Add(Split(lead, split));
        if (pivot != null)
        {
            var (buttons, visible) = Xlsx.Pivot.PivotCharts.Buttons(model.ChartSpace);
            said.Add(new XAttribute(Loext("data-pilot-source"), pivot), new XAttribute(Ns.C + "fieldButtons", (int)buttons), visible ? null : new XAttribute(Ns.C + "dropZonesVisible", 0));
        }
        if (model.Says(model.ChartSpace, "roundedCorners", missing: false))
            said.Add(new XAttribute(Ns.C + "roundedCorners", 1));
        if (!model.Says(model.Chart, "showDLblsOverMax", missing: true))
            said.Add(new XAttribute(Ns.C + "showDLblsOverMax", 0));
        if (looks.Title is { } title)
            said.Add(Title(H("title"), title, model.Title, 0));
        if (model.Legend is { } legend)
            said.Add(Legend(legend));
        said.Add(shapes);

        // The frame around a chart in depth and around a pie has no place of its own: walls are what other programs know.
        var plot = new XElement(H("plot-area"), Style(whole, (Deep || round) && looks.Plot is var ground && (ground.Fill is not NoFill || ground.Line is { Visible: true }) ? Painted(ground) : []), new XAttribute(H("data-source-has-labels"), "both"), Places());
        if (Deep)
        {
            plot.Add(View(round));
            // How high and how deep it is against its width, and that its place is that of the walls, only this engine knows.
            foreach (var share in new[] { "hPercent", "depthPercent" })
            {
                if (ChartModel.Number(model.Chart.Element(Ns.C + "view3D"), share) is { } said3D)
                    plot.Add(new XAttribute(Ns.C + share, Real(said3D)));
            }
            if (looks.Layout is { Inner: true })
                plot.Add(new XAttribute(Ns.C + "layoutTarget", "inner"));
        }
        if (looks.Layout is { Inner: true } inner && !Deep)
            plot.Add(new XElement(OdfNs.ChartOoo + "coordinate-region", Box(inner.X, inner.Y, inner.W, inner.H)));
        if (ChartRemarks.Read(model.PlotArea, "labels") is { } labels)
            plot.Add(new XAttribute(Ns.C + "labels", labels));
        if (round)
        {
            var names = Names(null);
            // A pie goes with the clock where its axis of values is turned round.
            if (sheets == null)
                names = table.Count > 0 && groups.SelectMany(g => g.Series).Any(s => s.Categories.Count > 0) ? $"{Own}.$A$2:.$A${table[0].Cells.Count + 1}" : null;
            plot.Add(new XElement(H("axis"), Say("dimension", "x"), Say("name", "primary-x"), Style([Say("visible", false)], paint.Line(null, false)), names != null ? Categories(names, null, groups) : null),
                new XElement(H("axis"), Say("dimension", "y"), Say("name", "primary-y"), Style([Say("visible", false), Say("reverse-direction", lead?.Backwards != true)], paint.Line(null, false))));
        }
        else
        {
            foreach (var second in new[] { false, true })
            {
                var mine = groups.Where(g => Second(g) == second).ToList();
                if (mine.Count == 0 && second)
                    break;
                if (second && mine.TrueForAll(g => g.IsPie))
                    plot.Add(new XElement(H("axis"), Say("dimension", "y"), Say("name", "secondary-y")));
                else
                    plot.Add(Axes(mine.Count > 0 ? [.. mine.OrderBy(g => g.IsPie)] : groups, second));
            }
        }
        var series = (lead is { Stacked: true } ? groups.OrderBy(g => g.Type != lead.Type) : groups.AsEnumerable()).SelectMany(g => Ordered(g).Select(s => (Group: g, Series: s))).ToList();
        // Areas one behind the other stand here from the front to the back.
        var areas = Enumerable.Range(0, series.Count).Where(i => series[i].Group.IsArea).ToList();
        if (areas.Count > 1 && !series[areas[0]].Group.Stacked && !Deep)
        {
            foreach (var (place, area) in areas.Zip(areas.Select(i => series[i]).Reverse().ToList()))
                series[place] = area;
        }
        // Where each stands for one who reads this: the prices of a stock are exchanged again.
        var at = series.Select((s, i) => (s.Series, Place: i)).ToDictionary(s => s.Series, s => s.Place);
        foreach (var group in groups.Where(g => g.Type == "stockChart"))
        {
            foreach (var (one, place) in group.Series.Zip(group.Series.Select(s => at[s]).Order()).ToList())
                at[one] = place;
        }
        plot.Add(series.Select(s => Series(s.Group, s.Series, Second(s.Group), lead!, at[s.Series])));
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
                // It stands beside the plot area, not in it.
                said.Add(new XElement(Loext("data-table"), Style([Shown("show-horizontal-border", "showHorzBorder"), Shown("show-vertical-border", "showVertBorder"), Shown("show-outline", "showOutline"), Shown("show-keys", "showKeys")],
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
        var bars = groups.Find(g => g.IsBar);
        yield return Say("vertical", bars?.Horizontal ?? lead.Horizontal);
        yield return Say("connect-bars", bars?.Element.Element(Ns.C + "serLines") != null);
        if (groups.Exists(g => g.HasLines))
        {
            var lines = groups.Where(g => g.HasLines).ToList();
            yield return Say("lines", lines.Exists(g => g.Series.Exists(s => looks.Outline(g, s, -1) is { Visible: true })));
            yield return Say("symbol-type", lines.Exists(g => g.Series.Exists(s => looks.Marker(g, s, -1) != null)) ? "automatic" : "none");
            yield return Say("interpolation", lines.TrueForAll(g => g.Series.TrueForAll(s => model.Says(s.Element, "smooth"))) ? "cubic-spline" : "none");
        }
        // Where a pie begins: one in depth is turned round for it. The standard counts against the clock from the right,
        // Excel with it from the top. At the top both begin with an angle in a unit, which neither of the two programs reads: each takes its own zero then.
        if (groups.Find(g => g.IsPie) is { } pie)
            yield return Say("angle-offset", (Deep ? looks.View.Y : pie.FirstSliceAngle) % 360 is var start && start != 0 ? Whole((450 - start) % 360) : "90deg");
        if (groups.Find(Ringed) is { } ring)
            yield return Say("hole-size", OdfUnits.PercentText(ring.HoleSize / 100));
        if (lead.Type == "stockChart")
            yield return Say("japanese-candle-stick", lead.Element.Element(Ns.C + "upDownBars") != null);
        yield return Say("include-hidden-cells", !model.Says(model.Chart, "plotVisOnly"));
        yield return Say("treat-empty-cells", ChartModel.Val(model.Chart, "dispBlanksAs") switch { "zero" => "use-zero", "span" => "ignore", _ => "leave-gap" });
        var itself = looks.Layout == null || ChartRemarks.Read(model.PlotArea?.Element(Ns.C + "layout"), "placed") == "itself";
        yield return Say("auto-position", itself);
        yield return Say("auto-size", itself);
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
        // By what the points were parted: OpenDocument only counts them.
        if (ChartModel.Val(group.Element, "splitType") is not ("pos" or "cust") and var how)
        {
            yield return new XAttribute(Ns.C + "splitType", how ?? "auto");
            if (ChartModel.Val(group.Element, "splitPos") is { } by)
                yield return new XAttribute(Ns.C + "splitPos", by);
        }
        // Other programs always draw lines between the two.
        if (group.Element.Element(Ns.C + "serLines") == null)
            yield return new XAttribute(Ns.C + "serLines", 0);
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
    XElement Title(XName name, TextRenderer.Looks words, XElement? element, double otherwise)
    {
        var body = element?.Element(Ns.C + "tx")?.Element(Ns.C + "rich") ?? element?.Element(Ns.C + "txPr");
        var (turn, stacked) = ChartRenderer.Looks.Turn(body, otherwise);
        var paragraphs = words.Paragraphs().ToList();
        var letters = (paragraphs.Find(p => p.Speaks) ?? paragraphs[0]).First;
        var place = element?.Name.LocalName == "dispUnitsLbl" ? null : looks.Place(element);
        // The lines of a title stand in its middle where nothing else is said, which only this engine is told.
        var aside = paragraphs.Count > 1 && paragraphs[0].Holder.Element(Ns.A + "pPr").Str("algn") is { } side && side != "ctr" ? new XAttribute(Ns.C + "algn", side is "r" ? "r" : "l") : null;
        return new XElement(name, aside, Source(element?.Element(Ns.C + "tx")) is { } cell ? new XAttribute(T("cell-range"), cell) : null, place is var (x, y, _, _) ? Box(x, y, null, null) : null, Style([Angle(turn), stacked ? new XAttribute(OdfNs.Style + "direction", "ttb") : null], Painted(looks.Of(element)), letters),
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
        if (ChartRemarks.Read(legend, "order") is { } order)
            result.Add(new XAttribute(Ns.C + "order", order));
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
        if (!second && !numbered)
            shared = names;
        var across = Axis("x", second, x, y, groups, numbered ? null : names);
        // Excel wants the names said at the second axes as at the first. Others that the points there have would stand at the first axes in LibreOffice, and turn
        // a chart with a table of its own inside out: they are said for this engine only.
        if (second && !numbered && shared != null)
        {
            var cat = Otherwise(groups)?.Element.Element(Ns.C + "cat");
            var own = Told(cat);
            object?[] others = [new XElement(H("categories"), new XAttribute(T("cell-range-address"), shared), own != null ? new XAttribute(Ns.C + "cell-range-address", own) : null), own == null && cat != null ? Kept(cat) : null];
            if (across.Element(H("grid")) is { } grid)
                grid.AddBeforeSelf(others);
            else
                across.Add(others);
        }
        yield return across;
        yield return Axis("y", second, y, x, groups, null);
        if (Deep && all.Find(a => a.Kind == "serAx") is { } z)
            yield return Axis("z", second, z, null, groups, null);
    }

    XElement Axis(string dimension, bool second, ChartAxis? axis, ChartAxis? other, List<ChartGroup> groups, string? names)
    {
        var said = new List<XObject?> { Say("visible", axis is { Deleted: false }) };
        XAttribute? format = null;
        var unit = 1.0;
        // Numbers can be shown in thousands, millions and so on; LibreOffice takes any other unit for one of these, so that other programs are given the numbers themselves.
        var plain = false;
        (XElement Label, TextRenderer.Looks Text)? units = null;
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
                else if (ChartRemarks.Read(axis.Element, "parts") is { } parts)
                    said.Add(Say("interval-minor-divisor", parts));
                unit = ChartRenderer.Looks.Divisor(axis);
                plain = unit is not (1 or 1e3 or 1e6 or 1e9 or 1e12);
                units = looks.Unit(axis);
            }
            else if (ChartModel.Number(axis.Element, "tickLblSkip") is > 1 and var skip)
                said.Add(Say("interval-major", Whole(skip)));
            // OpenDocument's nets go against the clock where nothing else is said (Excel lets those of all files go with it).
            said.Add(Say("reverse-direction", axis.Reversed != (dimension == "x" && groups.Exists(g => g.IsRadar))));
            foreach (var (which, marks) in new[] { ("major", axis.MajorTickMark), ("minor", axis.MinorTickMark) })
                said.AddRange([Say($"tick-marks-{which}-inner", marks is "in" or "cross"), Say($"tick-marks-{which}-outer", marks is "out" or "cross")]);
            said.Add(Say("display-label", axis.TickLabelPosition != "none"));
            if (dimension == "x" && !axis.IsValue)
            {
                // LibreOffice may break the names Office breaks. Of others it would rather leave some out than turn them (measured with days).
                // Its own charts say how theirs stand.
                var rules = ChartRemarks.Read(model.PlotArea, "labels") == null ? null : (ChartRemarks.Read(axis.Element, "names") ?? "").Split(' ');
                said.Add(new XAttribute(OdfNs.Text + "line-break", (rules?.Contains("break") ?? looks.Breaks(axis)) ? "true" : "false"));
                if (rules?.Contains("overlap") == true)
                    said.Add(Say("text-overlap", true));
                if (rules?.Contains("try-rows") == true)
                    said.Add(new XAttribute(OdfNs.Loext + "try-staggering-first", "true"));
                if (rules?.FirstOrDefault(rule => rule.StartsWith("rows", StringComparison.Ordinal)) is { } rows)
                    said.Add(Say("label-arrangement", rows == "rows" ? "stagger-even" : "stagger-odd"));
            }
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
            var dated = dimension == "x" && Days(axis) && code is null or "General";
            var linked = axis.Element.Element(Ns.C + "numFmt") is var own && (own == null || own.Bool("sourceLinked") == true);
            var cells = sheets != null && !apart;
            said.Add(Say("link-data-style-to-source", cells ? linked : !dated && (code == null || linked && code == "General")));
            if (sheets != null && apart && linked)
                said.Add(new XAttribute(Ns.C + "sourceLinked", 1));
            format = Format(dated ? "0" : unit == 1 || plain || code != null && !NumberFormat.Parse(code).IsGeneral ? code : "0.0", unit: plain ? 1 : unit);
            // Categories stand between the ticks where the other axis says so: with bars they always do, and a net would get one more corner.
            if (dimension == "x" && names != null && other is { IsValue: true } && other.CrossBetween != "midCat" && !groups.Exists(g => g.IsBar || g.IsRadar))
                said.Add(new XAttribute(OdfNs.Loext + "major-origin", "0.5"));
        }
        if (dimension == "y" && groups.Find(g => g.IsBar) is { } bars)
        {
            said.Add(Say("gap-width", Whole(bars.GapWidth)));
            said.Add(Say("overlap", Whole(bars.Overlap)));
        }
        var result = new XElement(H("axis"), Say("dimension", dimension), dimension == "z" ? Say("name", "primary-z") : Say("name", (second ? "secondary-" : "primary-") + dimension));
        if (dimension == "x" && axis != null && names != null)
        {
            result.Add(new XAttribute(OdfNs.ChartOoo + "axis-type", Days(axis) ? "date" : "text"));
            // Whether the names decide that, for this engine.
            if (model.Says(axis.Element, "auto") is var auto && auto != Days(axis))
                result.Add(new XAttribute(Ns.C + "auto", auto ? 1 : 0));
        }
        result.Add(Style(said, axis == null ? paint.Line(null, false) : paint.Line(looks.Line(axis), ends: false),
            axis == null ? null : looks.Letters(axis.Element, axis.IsValue ? "valueAxis" : axis.Kind == "serAx" ? "seriesAxis" : "categoryAxis"), format));
        // What the format has no words for, for this engine.
        if (axis is { IsValue: true } && other != null && axis.CrossBetween == "midCat" && !groups[0].IsScatter)
            result.Add(new XAttribute(Ns.C + "crossBetween", "midCat"));
        // Where it stands at zero because somebody said so its title stays where it is.
        if (axis?.CrossesAt == 0)
            result.Add(new XAttribute(Ns.C + "crossesAt", 0));
        if (axis?.LogBase is { } root && root != 10)
            result.Add(new XAttribute(Ns.C + "logBase", Real(root)));
        if (axis != null && unit != 1)
        {
            result.Add(ChartModel.Val(axis.Element.Element(Ns.C + "dispUnits")!, "builtInUnit") is { } known ? new XAttribute(Ns.C + "builtInUnit", known) : new XAttribute(Ns.C + "custUnit", Real(unit)),
                new XAttribute(Ns.C + "formatCode", looks.Format(axis) ?? "General"), units != null ? new XAttribute(Ns.C + "dispUnitsLbl", 1) : null);
        }
        if (axis != null && Days(axis))
            result.Add(DateScale(axis));
        if (axis != null && looks.TitleOf(axis) is { } title)
            result.Add(Title(H("title"), title, axis.Title, axis.Horizontal ? 0 : -90));
        else if (units is var (label, words))
        {
            // The unit the numbers are counted in is the title of an axis that has none.
            var unitName = Title(plain ? Ns.C + "title" : H("title"), words, label, axis!.Horizontal ? 0 : -90);
            unitName.Add(new XAttribute(Ns.C + "dispUnitsLbl", 1), label.Element(Ns.C + "tx") is { } typed && typed.Element(Ns.C + "rich") != null ? Kept(typed) : null,
                label.Element(Ns.C + "layout") is { HasElements: true } moved ? Kept(moved) : null);
            result.Add(unitName);
        }
        if (names != null)
            result.Add(Categories(names, axis, model.Groups));
        foreach (var (kind, grid) in new[] { ("major", axis?.MajorGridlines), ("minor", axis?.MinorGridlines) })
        {
            if (grid != null)
                result.Add(new XElement(H("grid"), Say("class", kind), Style([], paint.Line(looks.Grid(grid), ends: false))));
        }
        return result;
    }

    /// <summary>Where the names of the points stand; those that are numbers have a format of their own, which a table beneath the chart shows.</summary>
    XElement Categories(string names, ChartAxis? axis, List<ChartGroup> groups)
    {
        var code = groups.SelectMany(g => g.Series).Select(s => (string?)s.Element.Element(Ns.C + "cat")?.Descendants(Ns.C + "formatCode").FirstOrDefault()).FirstOrDefault(c => c != null);
        var from = groups.Where(g => !g.IsScatter).SelectMany(g => g.Series).Select(s => From("cell-range-address", s.Element.Element(Ns.C + "cat"))).FirstOrDefault(a => a != null);
        return new XElement(H("categories"), new XAttribute(T("cell-range-address"), names), from, code is { Length: > 0 } && code != (axis != null ? looks.Format(axis) : "General") ? new XAttribute(Ns.C + "formatCode", code) : null);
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
            if (Bare(group, series) && Fill.MainColor(fill) is { } main)
                line = new Outline(12700, new SolidFill(main), "solid", "flat", "round", 800000, "sng");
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

    /// <summary>
    /// Whether the areas of a net have no edges. Excel does not survive the word for filled nets (measured), and other programs show the
    /// lines of one without it, so that those have the color of the areas; this engine leaves them out again.
    /// </summary>
    bool Bare(ChartGroup group, ChartSeries series) => group.IsFilledRadar && looks.Outline(group, series, -1) is not { Visible: true };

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
    static IEnumerable<XObject?> Labels(ChartGroup group, ChartRenderer.LabelLook? label)
    {
        if (label == null)
            return [Say("data-label-number", "none"), Say("data-label-text", false), Say("data-label-symbol", false), Say("data-label-series", false)];
        var result = new List<XObject?>
        {
            Say("data-label-number", (label.Value || label.Bubble, label.Percent) switch { (true, true) => "value-and-percentage", (true, _) => "value", (_, true) => "percentage", _ => "none" }),
            // The value of a bubble is its size, for Excel how high it stands.
            group.IsBubble && label.Value ? new XAttribute(Ns.C + "showVal", label.Bubble ? "both" : "1") : null,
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

    /// <summary>The formats of the numbers labels show: of values, and of shares, which have that of the values beside them where it is one of shares.</summary>
    XAttribute?[] Formats(ChartRenderer.LabelLook? label, string usual) =>
        [Format(label is { Format: { } own } && (label.Value || !label.Percent) ? own : usual), label is { Percent: true } ? Format(label.Format is { } share && (!label.Value || share.Contains('%', StringComparison.Ordinal)) ? share : "0%", "percentage-data-style-name") : null];

    /// <summary>Whether labels show numbers as their cells do. LibreOffice knows no formats of a chart's own table, and has a language's own for shares: what they are shown in is said there, and for this engine that it was not chosen.</summary>
    XObject?[] Linked(ChartRenderer.LabelLook? label, string usual, bool point)
    {
        var linked = label?.Format == null;
        var told = linked && (label == null || !label.Percent && (sheets != null && !apart || NumberFormat.Parse(usual).IsGeneral));
        return [Say("link-data-style-to-source", told), told || !linked && !point ? null : new XAttribute(Ns.C + "sourceLinked", linked ? 1 : 0)];
    }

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
        var usual = series.FormatAt(Math.Max(point, 0));
        said.AddRange(Linked(label, usual, point >= 0));
        if (point < 0 && ChartRenderer.MeanLine(series) != null)
            said.Add(Say("mean-value", true));
        if (Bare(group, series))
            said.Add(new XAttribute(Ns.C + "noLine", 1));
        return Style(said, Drawn(group, series, point, marker), label?.Letters, Formats(label, usual));
    }

    /// <param name="place">Which of the series it is in the file, for those that read it.</param>
    XElement Series(ChartGroup group, ChartSeries series, bool second, ChartGroup lead, int place)
    {
        var values = series.Listed?.Values ?? series.Values;
        var name = series.Name;
        string? places = null, sizes = null;
        // Points nobody says a place of stand one after the other, on a sheet without a word where that is so for all.
        if (group.IsScatter && (sheets == null || series.XValues.Count > 0 || group.Series.Exists(s => s.XValues.Count > 0)))
        {
            places = Source(series.Element.Element(Ns.C + "xVal")) ?? Column("X", [.. (series.XValues.Count > 0 ? series.XValues : [.. Enumerable.Range(1, values.Count).Select(i => (double?)i)])
                .Select((v, i) => Formed(Cell(v), series.CategoryFormats.GetValueOrDefault(i) ?? series.CategoryFormatCode, "General"))], shared: true).Cells;
        }
        var tx = series.Element.Element(Ns.C + "tx");
        var label = looks.Label(group, series, -1);
        var usual = label?.Format ?? series.FormatAt(0);
        var (cells, head) = Source(ValuesOf(series)) is { } there ? (there, null)
            : Column(name, [.. values.Select((v, i) => Formed(Cell(v), (series.Listed?.Formats ?? series.ValueFormats).GetValueOrDefault(i) ?? series.FormatCode, usual))]);
        head = Source(tx) ?? head;
        if (group.IsBubble)
            sizes = Source(series.Element.Element(Ns.C + "bubbleSize")) ?? Column(name, [.. series.BubbleSizes.Select((v, i) => Formed(Cell(v), series.SizeFormatAt(i), "General"))]).Cells;
        var style = Look(group, series, -1, lead, label);
        var result = new XElement(H("series"), new XAttribute(H("values-cell-range-address"), sizes ?? cells), head != null ? new XAttribute(H("label-cell-address"), head) : null,
            From("values-cell-range-address", group.IsBubble ? series.Element.Element(Ns.C + "bubbleSize") : ValuesOf(series)), From("label-cell-address", tx), new XAttribute(H("class"), Ringed(lead) && group.IsPie ? "chart:circle" : Class(group)),
            group.IsBubble && model.Says(series.Element, "bubble3D") ? new XAttribute(Ns.C + "bubble3D", 1) : null,
            Ringed(lead) && group.IsPie && !Ringed(group) ? new XAttribute(Ns.C + "pie", 1) : null, new XAttribute(H("attached-axis"), second ? "secondary-y" : "primary-y"),
            // Pies that stand before the others lie behind them, on the first axes.
            second && group.IsPie && model.Groups.IndexOf(group) < model.Groups.FindIndex(g => !g.IsPie) ? new XAttribute(Ns.C + "primary", 1) : null, style);
        // The number and the place it has in the chart, where these are others than in the file.
        if ((int)(ChartModel.Number(series.Element, "order") ?? series.Index) is var order && (order != place || series.Index != place))
            result.Add(new XAttribute(Ns.C + "idx", series.Index), new XAttribute(Ns.C + "order", order));
        // A name that comes from no cell; the one Office gives a series without is only this for this engine.
        if (sheets != null && name.Length > 0)
            result.Add(head == null ? new XAttribute(Loext("label-string"), $"\"{name.Replace("\"", "\"\"", StringComparison.Ordinal)}\"") : null, tx == null ? new XAttribute(Ns.C + "auto", 1) : null);
        var hidden = model.Legend?.Elements(Ns.C + "legendEntry").Where(e => model.Says(e, "delete", missing: false)).Select(e => e.Element(Ns.C + "idx").Int("val") ?? -1).ToHashSet() ?? [];
        var varied = ChartRenderer.Looks.Varied(group);
        if (!varied && hidden.Contains(series.Index))
            result.Add(new XAttribute(Loext("hide-legend"), "true"));
        // The sizes of bubbles are their values; where they stand comes with the place upward first.
        if (sizes != null)
            result.Add(new XElement(H("domain"), new XAttribute(T("cell-range-address"), cells), From("cell-range-address", ValuesOf(series))));
        if (places != null)
            result.Add(new XElement(H("domain"), new XAttribute(T("cell-range-address"), places), From("cell-range-address", series.Element.Element(Ns.C + "xVal"))));
        if (series == Ordered(group).First() && Unsaid(group) is { Count: > 0 } kept)
            result.Add(new XElement(Ns.C + "group", kept));
        if (ChartRenderer.MeanLine(series) is { } mean)
            result.Add(new XElement(H("mean-value"), Style([], paint.Line(looks.Mean(mean, group, series), ends: false))));
        result.Add(series.Element.Elements(Ns.C + "trendline").Select(t => Trend(t, group, series)));
        foreach (var across in group.IsScatter ? new[] { false, true } : [false])
        {
            if (!group.IsPie && !group.IsRadar && !group.IsSurface && ChartRenderer.Looks.Bars(group, series, across) is { } bars)
                result.Add(Errors(bars, group, series, across));
        }
        result.Add(group.IsSurface ? series == group.Series[0] ? looks.Steps(group).Select(s => new XElement(H("data-point"), Style([], Painted(s)))) : [] : Points(group, series, lead, varied, style.Value, values.Count, hidden));
        return result;
    }

    /// <summary>
    /// What of a group OpenDocument has no words for, which is kept for this engine: how large bubbles are, how deep bars stand, and the
    /// lines from points down, between the highest and the lowest ones and from bar to bar.
    /// </summary>
    List<XElement> Unsaid(ChartGroup group)
    {
        var result = new List<XElement>();
        foreach (var part in group.Element.Elements().Where(e => e.Name.Namespace == Ns.C))
        {
            var said = part.Name.LocalName switch
            {
                "bubbleScale" => part.Str("val") is null or "100",
                "gapDepth" => part.Str("val") is null or "150",
                "showNegBubbles" => part.Str("val") is "0" or "false",
                "sizeRepresents" => part.Str("val") is null or "area",
                "serLines" => !part.HasElements,
                "hiLowLines" or "upDownBars" => group.Type == "stockChart",
                "dropLines" => false,
                "wireframe" => part.Str("val") is not ("1" or "true"),
                _ => true,
            };
            if (said)
                continue;
            result.Add(Kept(part));
        }
        return result;
    }

    /// <summary>A piece of the chart as this engine finds it again, its colors by themselves: the file has no theme.</summary>
    XElement Kept(XElement part)
    {
        var kept = new XElement(part);
        foreach (var color in kept.Descendants(Ns.A + "schemeClr").ToList())
        {
            var plain = looks.Colors.Resolve(color);
            color.ReplaceWith(OdfPaint.Color(plain.ToHex()[1..], plain.A));
        }
        return kept;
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
            // LibreOffice does not survive such a point of a ring among others: it is a word for this engine alone there.
            !p.Hidden ? null : Ringed(group) && !Ringed(lead) ? new XAttribute(Ns.C + "hideLegend", 1) : new XAttribute(Loext("hide-legend"), "true"), p.Shift, p.Label));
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
        if (kind == "moving-average" && ChartRemarks.Read(trendline, "moving") is { } above)
            Add("regression-moving-type", above);
        if (ChartModel.Number(trendline, "forward") is > 0 and var forward)
            said.Add(new XAttribute(Loext("regression-extrapolate-forward"), Real(forward)));
        if (ChartModel.Number(trendline, "backward") is > 0 and var backward)
            said.Add(new XAttribute(Loext("regression-extrapolate-backward"), Real(backward)));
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
            var placed = label?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout") is { } manual && ChartModel.Val(manual, "xMode") == "edge" && ChartModel.Val(manual, "yMode") == "edge" ? looks.Place(label) : null;
            // LibreOffice puts words without a place at the beginning of the line and shows all digits of their numbers: it is told what Office does by itself.
            var auto = placed == null ? looks.WordsAt(series, trendline) : null;
            var brief = code is null or "General" ? ChartRenderer.Looks.Short(trendline, group, series, squared) : null;
            words = new XElement(H("equation"), Say("display-equation", equation), Say("display-r-square", squared), placed is var (x, y, _, _) ? Box(x, y, null, null) : auto is var (left, top) ? Box(left, top, null, null) : null,
                auto != null ? new XAttribute(Ns.C + "auto", 1) : null, brief != null ? new XAttribute(Ns.C + "formatCode", "General") : null,
                Style([], Painted(looks.Of(label)), looks.Letters(label, "trendlineLabel"), Format(brief ?? (code is "General" ? null : code))),
                // Words somebody wrote in place of the equation have no place in OpenDocument.
                label?.Element(Ns.C + "tx") is { } typed ? Kept(typed) : null,
                // Nor has the way somebody moved it from where Office puts it.
                auto != null && label?.Element(Ns.C + "layout") is { HasElements: true } moved ? Kept(moved) : null);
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
            case "stdDev" when amount == 1:
                said.Add(Say("error-category", "standard-deviation"));
                break;
            case "stdDev":
                // OpenDocument has a word for one deviation only: bars as long as several of them are what other programs can draw.
                var far = ChartRenderer.Looks.Reaches(group, series, bars, across).OfType<(double Low, double Middle, double High)>().Select(r => Math.Max(r.High - r.Middle, r.Middle - r.Low)).DefaultIfEmpty(0).Max();
                said.AddRange([Say("error-category", "constant"), Say("error-upper-limit", Real(far)), Say("error-lower-limit", Real(far)), new XAttribute(Ns.C + "deviations", Real(amount))]);
                break;
            case "stdErr":
                said.Add(Say("error-category", "standard-error"));
                break;
            case "cust" when Constant(bars) is var (up, down):
                said.AddRange([Say("error-category", "constant"), Say("error-upper-limit", Real(up)), Say("error-lower-limit", Real(down))]);
                break;
            case "cust":
                said.Add(Say("error-category", "cell-range"));
                foreach (var (part, name) in new[] { ("plus", "error-upper-range"), ("minus", "error-lower-range") })
                {
                    if (bars.Element(Ns.C + part) is { } given)
                        said.AddRange([Say(name, Source(given) ?? Column(part == "plus" ? "+" : "−", [.. ChartModel.Numbers(given).Values.Select(Cell)], shared: true).Cells), From(name, given)]);
                }
                break;
            default:
                said.AddRange([Say("error-category", "constant"), Say("error-upper-limit", Real(amount)), Say("error-lower-limit", Real(amount))]);
                break;
        }
        if (model.Says(bars, "noEndCap"))
            said.Add(new XAttribute(Ns.C + "noEndCap", 1));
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
