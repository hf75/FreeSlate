using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Pptx.Charts;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Ods;

namespace FreeSlate.Odf;

/// <summary>
/// A chart of OpenDocument (chart:chart) as one of DrawingML (c:chartSpace) with a workbook of its numbers, so that it can
/// be edited as any other of Office's. The places of its title, legend and axes are taken as the file says them, since
/// the program that wrote it has laid them out.
/// </summary>
sealed class OdfChart
{
    static readonly XNamespace A = Ns.A, C = Ns.C, R = Ns.R, H = OdfNs.Chart;

    /// <summary>The colors LibreOffice gives series that name none, in turn.</summary>
    static readonly string[] Palette = ["004586", "FF420E", "FFD320", "579D1C", "7E0021", "83CAFF", "314004", "AECF00", "4B1F6F", "FF950E", "C5000B", "0084D1"];

    readonly OdfDocument document;
    readonly OdfStyles styles;
    readonly OdfText text;
    readonly OdfPaint paint;
    readonly string part;
    readonly XElement chart, plot;
    readonly double width, height;
    readonly bool byOffice;
    readonly Grid grid;
    readonly OdsStyles formats = new();

    /// <summary>What the chart says of how it is drawn as a whole: with its own style, or with the one of its plot area.</summary>
    readonly OdfLook whole;

    readonly List<XElement> axes;

    /// <summary>Whether any of the chart's kinds has bars, which stand between the ticks of the axis.</summary>
    bool barred;

    /// <summary>The next column of the chart's own table for a series whose address names a table elsewhere.</summary>
    int next = 1;

    OdfChart(OdfDocument document, OfficeParts parts, string part, XElement chart, XElement plot)
    {
        (this.document, this.part, this.chart, this.plot, styles, byOffice) = (document, part, chart, plot, document.Styles, document.ByOffice);
        text = new OdfText(document, parts, (_, _) => null);
        paint = new OdfPaint(document, bytes => parts.Picture(part, bytes));
        (width, height) = (OdfUnits.Points((string?)chart.Attribute(OdfNs.Svg + "width")) ?? 0, OdfUnits.Points((string?)chart.Attribute(OdfNs.Svg + "height")) ?? 0);
        grid = new Grid(chart.Element(OdfNs.Table + "table"));
        whole = Said(chart, "chart").With(plot.Attribute(H + "style-name") is { } named && styles.Find("chart", named.Value) is { } style ? style.Element.Elements(OdfNs.Style + "chart-properties").FirstOrDefault() : null);
        axes = [.. plot.Elements(H + "axis")];
        foreach (var root in document.Roots)
            formats.Read(root, content: true);
    }

    /// <summary>
    /// Adds the chart a document holds to a package's parts.
    /// </summary>
    /// <param name="from">The part that shows it.</param>
    /// <param name="scale">How much larger the chart is shown than it says it is: its letters and lines grow with it.</param>
    /// <returns>The id of its relationship; null for a document without a chart.</returns>
    public static string? Add(OfficeParts parts, string folder, string from, OdfDocument document, double scale = 1)
    {
        if (document.Body.Element(H + "chart") is not { } chart || chart.Element(H + "plot-area") is not { } plot)
            return null;
        var number = 1;
        while (parts.Has($"{folder}/charts/chart{number}.xml"))
            number++;
        var part = $"{folder}/charts/chart{number}.xml";
        var made = new OdfChart(document, parts, part, chart, plot);
        if (made.Space() is not { } space)
            return null;
        if (Math.Abs(scale - 1) > 0.02 && scale is > 0.01 and < 100)
            Grow(space, scale);
        var book = $"{folder}/embeddings/Microsoft_Excel_Worksheet{(number == 1 ? "" : (number - 1).ToString(CultureInfo.InvariantCulture))}.xlsx";
        parts.Add(part, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", space);
        made.Shapes(parts, folder, space);
        parts.Add(book, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", made.grid.Book());
        var data = new XElement(C + "externalData", new XAttribute(R + "id", parts.Relate(part, "package", book)), Value("autoUpdate", 0));
        if (space.Element(C + "userShapes") is { } drawn)
            drawn.AddBeforeSelf(data);
        else
            space.Add(data);
        return parts.Relate(from, "chart", part);
    }

    /// <summary>The shapes that lie on a chart, in a drawing of their own.</summary>
    void Shapes(OfficeParts parts, string folder, XElement space)
    {
        var shapes = chart.Elements().Where(e => e.Name.Namespace == OdfNs.Draw).Concat(chart.Element(OdfNs.Table + "shapes")?.Elements() ?? []).ToList();
        if (shapes.Count == 0 || width <= 0 || height <= 0)
            return;
        XNamespace cdr = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
        var number = 1;
        while (parts.Has($"{folder}/drawings/drawing{number}.xml"))
            number++;
        var drawing = $"{folder}/drawings/drawing{number}.xml";
        var root = new XElement(C + "userShapes", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A), new XAttribute(XNamespace.Xmlns + "r", R), new XAttribute(XNamespace.Xmlns + "cdr", cdr));
        parts.Add(drawing, "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml", root);
        foreach (var (shape, place) in OdfPresentation.Beside(document, parts, folder).Loose(drawing, shapes))
        {
            foreach (var element in shape.DescendantsAndSelf().Where(e => e.Name.Namespace == Ns.P).ToList())
                element.Name = cdr + element.Name.LocalName;
            foreach (var properties in shape.DescendantsAndSelf().Where(e => e.Name.Namespace == cdr && e.Name.LocalName.StartsWith("nv", StringComparison.Ordinal)))
                properties.Elements(cdr + "nvPr").Remove();
            shape.SetAttributeValue("macro", "");
            if (shape.Name.LocalName == "sp")
                shape.SetAttributeValue("textlink", "");
            XElement Corner(string name, double x, double y) => new(cdr + name, new XElement(cdr + "x", Real(Math.Round(Math.Clamp(x / width, 0, 1), 5))), new XElement(cdr + "y", Real(Math.Round(Math.Clamp(y / height, 0, 1), 5))));
            root.Add(new XElement(cdr + "relSizeAnchor", Corner("from", place.X, place.Y), Corner("to", place.X + place.Width, place.Y + place.Height), shape));
        }
        if (root.HasElements)
            space.Add(new XElement(C + "userShapes", new XAttribute(R + "id", parts.Relate(part, "chartUserShapes", drawing))));
    }

    /// <summary>Makes the letters, lines and marks of a chart larger or smaller.</summary>
    static void Grow(XElement space, double scale)
    {
        foreach (var size in space.Descendants().Attributes("sz").ToList())
            size.Value = Whole(Math.Clamp((double)size * scale, 100, 400000));
        foreach (var width in space.Descendants(A + "ln").Attributes("w").ToList())
            width.Value = Whole(Math.Min((double)width * scale, 20116800));
        foreach (var size in space.Descendants(C + "marker").Elements(C + "size").Attributes("val").ToList())
            size.Value = Whole(Math.Clamp((double)size * scale, 2, 72));
    }

    static string Whole(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);
    static string Real(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    static XElement Value(string name, object value) => new(C + name, new XAttribute("val", value is double number ? Real(number) : value is bool yes ? yes ? 1 : 0 : value));
    static double? Number(string? text) => double.TryParse(text?.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value) ? value : null;

    OdfLook Said(XElement? element, string kind) => (string?)element?.Attribute(H + "style-name") is { } name ? styles.Look("chart", name, kind) : styles.DefaultLook("chart", kind);

    /// <summary>A property of a chart, by the standard's name or by the one LibreOffice had before the standard did.</summary>
    static string? Of(OdfLook look, string name) => look[H + name] ?? look[OdfNs.Loext + name];

    static bool Yes(OdfLook look, string name) => Of(look, name) == "true";

    // ---------------------------------------------------------------- the numbers

    /// <summary>The table a chart carries its numbers in, and the workbook made of it.</summary>
    sealed class Grid
    {
        public readonly Dictionary<(int Row, int Column), (double? Number, string Text, bool Date)> Cells = [];
        public const string Sheet = "Sheet1";

        /// <summary>Where the numbers of a table elsewhere are copied to, by the address the copy remarks.</summary>
        public readonly Dictionary<string, (int Row, int Column)> Copied = new(StringComparer.Ordinal);

        /// <summary>The levels a point's name has, from the outermost on.</summary>
        public readonly Dictionary<(int Row, int Column), List<string>> Levels = [];

        /// <summary>The table's name, which the addresses of the chart's own numbers begin with.</summary>
        public string Name { get; } = "local-table";

        public Grid(XElement? table)
        {
            if (table == null)
                return;
            Name = (string?)table.Attribute(OdfNs.Table + "name") ?? Name;
            var row = 0;
            foreach (var line in Lines(table))
            {
                var again = Math.Clamp(OdfUnits.Whole((string?)line.Attribute(OdfNs.Table + "number-rows-repeated")) ?? 1, 1, 65536);
                var column = 0;
                var filled = false;
                foreach (var cell in line.Elements().Where(e => e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-cell" or "covered-table-cell"))
                {
                    var times = Math.Clamp(OdfUnits.Whole((string?)cell.Attribute(OdfNs.Table + "number-columns-repeated")) ?? 1, 1, 16384);
                    if (cell.Element(OdfNs.Draw + "g")?.Element(OdfNs.Svg + "desc") is { Value.Length: > 0 } address)
                        Copied.TryAdd(address.Value, (row, column));
                    if (cell.Element(OdfNs.Text + "list") is { } levels)
                        Levels[(row, column)] = [.. levels.Elements(OdfNs.Text + "list-item").Select(i => string.Concat(i.Elements(OdfNs.Text + "p").Select(Plain)))];
                    if (Read(cell) is { } said && Cells.Count < 1 << 20)
                    {
                        filled = true;
                        for (var i = 0; i < Math.Min(times, 1024); i++)
                        {
                            for (var j = 0; j < Math.Min(again, 1024); j++)
                                Cells[(row + j, column + i)] = said;
                        }
                    }
                    column += times;
                }
                row += filled ? again : Math.Min(again, 1024);
            }
        }

        /// <summary>The first column no number stands in.</summary>
        public int Beside => Cells.Count == 0 ? 1 : Cells.Keys.Max(c => c.Column) + 1;

        static IEnumerable<XElement> Lines(XElement holder)
        {
            foreach (var child in holder.Elements().Where(e => e.Name.Namespace == OdfNs.Table))
            {
                if (child.Name.LocalName == "table-row")
                    yield return child;
                else if (child.Name.LocalName is "table-header-rows" or "table-rows" or "table-row-group")
                {
                    foreach (var line in Lines(child))
                        yield return line;
                }
            }
        }

        static (double?, string, bool)? Read(XElement cell)
        {
            var said = string.Join(" ", cell.Elements(OdfNs.Text + "p").Select(Plain));
            switch ((string?)cell.Attribute(OdfNs.Office + "value-type"))
            {
                case "float" or "percentage" or "currency":
                    return Number((string?)cell.Attribute(OdfNs.Office + "value")) is { } number ? (number, said, false) : null;
                case "boolean":
                    return ((string?)cell.Attribute(OdfNs.Office + "boolean-value") == "true" ? 1 : 0, said, false);
                case "date":
                    return DateTime.TryParse((string?)cell.Attribute(OdfNs.Office + "date-value"), CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) ? ((date - new DateTime(1899, 12, 30)).TotalDays, said, true) : said.Length > 0 ? (null, said, false) : null;
                case "time":
                    return OdfUnits.Seconds((string?)cell.Attribute(OdfNs.Office + "time-value")) is { } seconds ? (seconds / 86400, said, true) : null;
                default:
                    // Our own files say the number that a name was.
                    return Number((string?)cell.Attribute(C + "v")) is { } named ? (named, said, false) : said.Length > 0 ? (null, said, false) : null;
            }
        }

        public byte[] Book()
        {
            var book = Workbook.Create(Sheet);
            var sheet = book.Sheets[0];
            foreach (var ((row, column), (number, words, _)) in Cells)
            {
                if (row < 1 << 20 && column < 16384)
                    sheet[row, column] = number is { } value ? value : words;
            }
            // Names of several levels stand in columns of their own beside the numbers.
            foreach (var ((row, _), levels) in Levels)
            {
                for (var i = 0; i < levels.Count && Beside + i < 16384; i++)
                {
                    if (levels[i].Length > 0)
                        sheet[row, Beside + i] = levels[i];
                }
            }
            return book.ToArray();
        }
    }

    /// <summary>Cells in the order a series counts them, and how the workbook names them.</summary>
    sealed record Cells(List<(int Row, int Column)> Places, string Formula, int Across);

    /// <summary>The cells an address means: those of the chart's own table; for one elsewhere the next column of the copy it carries.</summary>
    Cells? Find(string? address, bool label = false)
    {
        var areas = OdsReader.Addresses(address);
        if (areas.Count == 0)
            return null;
        var own = areas.All(a => a.Sheet.Length == 0 || a.Sheet == grid.Name || a.Sheet == "local-table");
        if (!own)
        {
            // The copy remarks which cells it is of; else it has the names of the points first, then a column for each series, its name above.
            var last = grid.Cells.Count == 0 ? 0 : grid.Cells.Keys.Max(c => c.Row);
            var count = (int)Math.Min(areas.Sum(a => a.Range.Count), 1 << 20);
            if (grid.Copied.TryGetValue(address!, out var copy))
                areas = [("", new RangeRef(copy.Row, copy.Column, copy.Row + count - 1, copy.Column))];
            else
            {
                var column = label ? next : next++;
                areas = [("", label ? new RangeRef(0, column, 0, column) : new RangeRef(1, column, Math.Max(1, last), column))];
            }
        }
        var places = new List<(int, int)>();
        foreach (var (_, range) in areas)
        {
            if (range.Count > 1 << 20)
                return null;
            for (var row = range.Row; row <= range.LastRow; row++)
            {
                for (var column = range.Column; column <= range.LastColumn; column++)
                    places.Add((row, column));
            }
        }
        var names = areas.Select(a => $"{Grid.Sheet}!{a.Range.Address()}").ToList();
        return new Cells(places, names.Count == 1 ? names[0] : $"({string.Join(",", names)})", areas.Count == 1 && areas[0].Range is { Rows: > 1, Columns: > 1 } several ? several.Columns : 1);
    }

    double? NumberAt((int, int) place) => grid.Cells.TryGetValue(place, out var cell) ? cell.Number : null;
    string? TextAt((int, int) place) => grid.Cells.TryGetValue(place, out var cell) ? cell.Text.Length > 0 || cell.Number == null ? cell.Text : Real(cell.Number.Value) : null;

    static XElement Points(string name, int count, IEnumerable<(int Index, string Value)> points, string? code = null) => new(C + name, code != null ? new XElement(C + "formatCode", code) : null, Value("ptCount", count),
        points.Select(p => new XElement(C + "pt", new XAttribute("idx", p.Index), new XElement(C + "v", p.Value))));

    XElement Numbers(string name, Cells cells, string code) => new(C + name, new XElement(C + "numRef", new XElement(C + "f", cells.Formula),
        Points("numCache", cells.Places.Count, cells.Places.Select((p, i) => (i, NumberAt(p))).Where(p => p.Item2 != null).Select(p => (p.i, Real(p.Item2!.Value))), code)));

    /// <summary>The names of points: words, numbers or dates, or several levels of words.</summary>
    XElement Categories(string name, Cells cells, string code)
    {
        if (cells.Across > 1)
        {
            // Several columns are levels, the last one next to the axis.
            var rows = cells.Places.Count / cells.Across;
            return new XElement(C + name, new XElement(C + "multiLvlStrRef", new XElement(C + "f", cells.Formula), new XElement(C + "multiLvlStrCache", Value("ptCount", rows),
                Enumerable.Range(0, cells.Across).Reverse().Select(level => new XElement(C + "lvl", Enumerable.Range(0, rows).Select(row => (row, Words: TextAt(cells.Places[row * cells.Across + level]))).Where(p => !string.IsNullOrEmpty(p.Words))
                    .Select(p => new XElement(C + "pt", new XAttribute("idx", p.row), new XElement(C + "v", p.Words))))))));
        }
        if (cells.Places.Exists(p => grid.Levels.TryGetValue(p, out var levels) && levels.Count > 1))
        {
            var deep = cells.Places.Max(p => grid.Levels.TryGetValue(p, out var levels) ? levels.Count : 0);
            var beside = new RangeRef(cells.Places[0].Row, grid.Beside, cells.Places[^1].Row, grid.Beside + deep - 1);
            return new XElement(C + name, new XElement(C + "multiLvlStrRef", new XElement(C + "f", $"{Grid.Sheet}!{beside.Address()}"), new XElement(C + "multiLvlStrCache", Value("ptCount", cells.Places.Count),
                Enumerable.Range(0, deep).Reverse().Select(level => new XElement(C + "lvl", cells.Places.Select((p, i) => (i, Words: grid.Levels.TryGetValue(p, out var levels) && level < levels.Count ? levels[level] : "")).Where(p => p.Words.Length > 0)
                    .Select(p => new XElement(C + "pt", new XAttribute("idx", p.i), new XElement(C + "v", p.Words))))))));
        }
        var known = cells.Places.Where(grid.Cells.ContainsKey).ToList();
        if (known.Count > 0 && known.TrueForAll(p => grid.Cells[p].Number != null))
            return Numbers(name, cells, known.Exists(p => grid.Cells[p].Date) && code == "General" ? "m/d/yyyy" : code);
        return new XElement(C + name, new XElement(C + "strRef", new XElement(C + "f", cells.Formula), Points("strCache", cells.Places.Count, cells.Places.Select((p, i) => (i, TextAt(p))).Where(p => p.Item2 != null).Select(p => (p.i, p.Item2!)))));
    }

    // ---------------------------------------------------------------- series

    sealed class Series
    {
        public required XElement Element { get; init; }
        public required string Class { get; init; }
        public required Cells Values { get; init; }
        public Cells? Name { get; init; }
        public string? Words { get; init; }
        public Cells? Places { get; init; }
        public Cells? Sizes { get; init; }
        public bool Second { get; init; }
        public required int Index { get; init; }
        public required OdfLook Chart { get; init; }
        public required OdfLook Graphic { get; init; }
    }

    sealed class Group
    {
        public required string Class { get; init; }
        public required bool Second { get; init; }

        /// <summary>How the group is drawn: what the chart says for its first kind, for others what their series say.</summary>
        public required OdfLook Look { get; init; }

        public List<Series> Series { get; } = [];
    }

    List<Series> ReadSeries(string kind, Cells? names)
    {
        var result = new List<Series>();
        Cells? shared = null;
        var elements = plot.Elements(H + "series").ToList();
        // The prices of a stock come here with the lowest before the highest; Office wants them the other way round.
        if (!byOffice && elements.Where(e => ((string?)e.Attribute(H + "class") ?? kind) == "chart:stock").ToList() is { Count: 3 or 4 } prices)
        {
            var (low, high) = (elements.IndexOf(prices[^3]), elements.IndexOf(prices[^2]));
            (elements[low], elements[high]) = (elements[high], elements[low]);
        }
        foreach (var element in elements)
        {
            var own = (string?)element.Attribute(H + "class") ?? kind;
            var name = Find((string?)element.Attribute(H + "label-cell-address"), label: true);
            if (Find((string?)element.Attribute(H + "values-cell-range-address")) is not { } values)
                continue;
            var domains = element.Elements(H + "domain").Select(d => Find((string?)d.Attribute(OdfNs.Table + "cell-range-address"))).Where(d => d != null).ToList();
            Cells? sizes = null, places = null;
            if (own == "chart:bubble")
            {
                // The values are the sizes, the places up and across the domains; Office writes those across first.
                if (byOffice && domains.Count > 1)
                    domains.Reverse(0, 2);
                if (domains.Count == 0)
                    continue;
                (sizes, values, places) = (values, domains[0]!, domains.Count > 1 ? domains[1] : shared);
            }
            else if (own == "chart:scatter")
                places = domains.Count > 0 ? domains[0] : shared;
            shared = places ?? shared;
            result.Add(new Series
            {
                Element = element, Class = own, Values = values, Name = name, Words = (string?)element.Attribute(OdfNs.Loext + "label-string"), Places = places ?? (own is "chart:scatter" or "chart:bubble" ? null : names), Sizes = sizes,
                Second = ((string?)element.Attribute(H + "attached-axis") ?? "").StartsWith("secondary", StringComparison.Ordinal), Index = result.Count, Chart = Said(element, "chart"), Graphic = Said(element, "graphic"),
            });
        }
        return result;
    }

    XElement? AxisOf(string dimension, bool second) => axes.Find(a => (string?)a.Attribute(H + "dimension") == dimension && ((string?)a.Attribute(H + "name") ?? "").StartsWith("secondary", StringComparison.Ordinal) == second);

    static bool Lined(string kind) => kind is "chart:line" or "chart:scatter" or "chart:radar" or "chart:stock";

    /// <summary>The code of the numbers a style shows, "General" where it says none.</summary>
    string Code(XElement? element, string attribute = "data-style-name") =>
        element != null && styles.Find("chart", (string?)element.Attribute(H + "style-name")) is { } style && formats.DataStyle((string?)style.Element.Attribute(OdfNs.Style + attribute)) is { } data ? OdsNumberFormats.Code(formats, data) : "General";

    /// <summary>The colors and lines of an area (c:spPr).</summary>
    XElement Look(OdfLook graphic, string fill, string line, string? color = null)
    {
        if (color != null && graphic[OdfNs.Draw + "fill-color"] == null)
            graphic = graphic.With(new XElement("said", new XAttribute(OdfNs.Draw + "fill-color", "#" + color)));
        return new XElement(C + "spPr", paint.Fill(graphic, Math.Max(width, 1), Math.Max(height, 1), fill), paint.Line(graphic, line, ends: false));
    }

    string ColorOf(Series series) => OdfUnits.Color(series.Graphic[OdfNs.Draw + "fill-color"]) ?? (Lined(series.Class) ? OdfUnits.Color(series.Graphic[OdfNs.Svg + "stroke-color"]) : null) ?? Palette[series.Index % Palette.Length];

    XElement SeriesLook(Series series, OdfLook graphic, string color)
    {
        if (!Lined(series.Class))
            return Look(graphic, "solid", "none", color);
        // A line has the color of its strokes, where it names none that of its marks.
        if (graphic[OdfNs.Svg + "stroke-color"] == null)
            graphic = graphic.With(new XElement("said", new XAttribute(OdfNs.Svg + "stroke-color", "#" + color)));
        return new XElement(C + "spPr", paint.Line(graphic, series.Class == "chart:stock" ? "none" : "solid", ends: false));
    }

    static readonly string[] Symbols = ["square", "diamond", "arrow-down", "arrow-up", "arrow-right", "arrow-left", "bow-tie", "hourglass", "circle", "star", "x", "plus", "asterisk", "horizontal-bar", "vertical-bar"];

    XElement Marker(OdfLook said, OdfLook graphic, Series series, string color)
    {
        var type = Of(said, "symbol-type") ?? Of(whole, "symbol-type") ?? "none";
        if (type == "none")
            return new XElement(C + "marker", Value("symbol", "none"));
        var name = type == "automatic" ? byOffice ? null : Symbols[series.Index % Symbols.Length] : Of(said, "symbol-name");
        var size = Math.Clamp(Math.Round(Math.Max(OdfUnits.Points(Of(said, "symbol-width")) ?? 0, OdfUnits.Points(Of(said, "symbol-height")) ?? 0)), 0, 72);
        var symbol = name switch
        {
            null => "auto", "square" => "square", "diamond" or "bow-tie" or "hourglass" => "diamond", "circle" => "circle", "x" => "x", "plus" => "plus", "star" or "asterisk" => "star", "horizontal-bar" => "dash", "vertical-bar" => "dot",
            _ => "triangle",
        };
        var fill = graphic[OdfNs.Draw + "fill-color"] is { } own ? OdfUnits.Color(own) ?? color : color;
        XElement painted = new(A + "solidFill", OdfPaint.Color(fill));
        if (type == "image" && said.Child(H + "symbol-image") is { } image && document.Bytes(image) is { } bytes && paint.Picture(bytes) is { } picture)
            (symbol, painted) = ("picture", new XElement(A + "blipFill", new XElement(A + "blip", new XAttribute(R + "embed", picture)), new XElement(A + "stretch", new XElement(A + "fillRect"))));
        // Signs of lines alone are drawn by their outlines.
        var hollow = symbol is "x" or "plus" or "picture" || name == "asterisk";
        return new XElement(C + "marker", Value("symbol", symbol), size > 0 ? Value("size", (int)Math.Max(2, size)) : null,
            byOffice && symbol == "auto" ? null : new XElement(C + "spPr", symbol is "x" or "plus" || name == "asterisk" ? new XElement(A + "noFill") : painted,
                new XElement(A + "ln", new XAttribute("w", 9525), hollow && symbol != "picture" ? new XElement(A + "solidFill", OdfPaint.Color(fill)) : new XElement(A + "noFill"))),
            // Marks DrawingML has none of are remarked for this engine.
            name is "arrow-down" or "arrow-left" or "arrow-right" or "bow-tie" or "hourglass" or "star" or "vertical-bar" ? ChartRemarks.Write("symbol", name) : null);
    }

    XElement MakeSeries(Series series, Group group, int order)
    {
        var (kind, index) = (series.Class, series.Index);
        var color = ColorOf(series);
        var round = kind is "chart:circle" or "chart:ring";
        var result = new XElement(C + "ser", Value("idx", index), Value("order", order));
        if (series.Name != null && series.Name.Places.Exists(p => TextAt(p) is { Length: > 0 }))
            result.Add(new XElement(C + "tx", new XElement(C + "strRef", new XElement(C + "f", series.Name.Formula), Points("strCache", 1, [(0, string.Join(" ", series.Name.Places.Select(TextAt).Where(t => !string.IsNullOrEmpty(t))))]))));
        else if (series.Words is { Length: > 0 } words)
            result.Add(new XElement(C + "tx", new XElement(C + "v", words)));
        else if (!byOffice && series.Name != null)
            result.Add(new XElement(C + "tx", new XElement(C + "v", "Column " + Column(series.Values.Places[0].Column))));
        if (!round)
            result.Add(SeriesLook(series, series.Graphic, color));
        if (kind is "chart:bar" or "chart:bubble")
            result.Add(Value("invertIfNegative", 0));
        // Office piles pictures up in a bar that repeats them.
        if ((byOffice || document.Ours) && kind == "chart:bar" && series.Graphic[OdfNs.Draw + "fill"] == "bitmap" && (series.Graphic[OdfNs.Style + "repeat"] ?? "repeat") == "repeat" && result.Element(C + "spPr")?.Element(A + "blipFill")?.Element(A + "tile") is { } tiles)
        {
            tiles.ReplaceWith(new XElement(A + "stretch", new XElement(A + "fillRect")));
            result.Add(new XElement(C + "pictureOptions", Value("pictureFormat", series.Chart[C + "pictureFormat"] is "stackScale" ? "stackScale" : "stack"),
                Number(series.Chart[C + "pictureStackUnit"]) is > 0 and var many ? Value("pictureStackUnit", many) : null));
        }
        if (Lined(kind))
            result.Add(Marker(series.Chart, series.Graphic, series, color));
        if (round && Number(Of(series.Chart, "pie-offset")) is > 0 and var apart)
            result.Add(Value("explosion", (int)Math.Min(apart, 400)));
        var labels = Labels(series, group);
        result.Add(DataPoints(series, color, labels));
        if (labels is { HasElements: true })
            result.Add(labels);
        foreach (var curve in series.Element.Elements().Where(e => e.Name.LocalName == "regression-curve"))
            result.Add(Trendline(curve));
        if (kind is not ("chart:circle" or "chart:ring" or "chart:radar" or "chart:filled-radar" or "chart:stock"))
        {
            foreach (var bars in series.Element.Elements(H + "error-indicator"))
                result.Add(ErrorBars(series, Said(bars, "chart") is var how && Of(how, "error-category") == null && byOffice ? whole : how, Said(bars, "graphic"), (string?)bars.Attribute(H + "dimension") == "x" ? "x" : "y"));
            if (!series.Element.Elements(H + "error-indicator").Any())
                result.Add(ErrorBars(series, series.Chart, series.Graphic.With(new XElement("said", new XAttribute(OdfNs.Draw + "stroke", "solid"), new XAttribute(OdfNs.Svg + "stroke-color", "#000000"))), "y"));
        }
        var code = Code(series.Element);
        if (kind is "chart:scatter" or "chart:bubble")
        {
            if (series.Places != null)
                result.Add(Categories("xVal", series.Places, "General"));
            result.Add(Numbers("yVal", series.Values, code));
            if (series.Sizes != null)
                result.Add(Numbers("bubbleSize", series.Sizes, "General"), Value("bubble3D", 0));
        }
        else
        {
            if (series.Places != null)
                result.Add(Categories("cat", series.Places, Code(AxisOf("x", false))));
            result.Add(Numbers("val", series.Values, code));
        }
        if (kind == "chart:bar" && Deep && (Of(series.Chart, "solid-type") ?? Of(whole, "solid-type")) is { } solid && solid != "cuboid")
            result.Add(Value("shape", solid is "cylinder" or "cone" or "pyramid" ? solid : "box"));
        if (kind is "chart:line" or "chart:scatter" or "chart:stock")
            result.Add(Value("smooth", (Of(series.Chart, "interpolation") ?? Of(whole, "interpolation")) is "cubic-spline" or "b-spline"));
        return result;
    }

    static string Column(int column)
    {
        var name = "";
        for (column++; column > 0; column = (column - 1) / 26)
            name = (char)('A' + (column - 1) % 26) + name;
        return name;
    }

    /// <summary>The points that look otherwise than their series; their labels are added to the series' ones.</summary>
    List<XElement> DataPoints(Series series, string color, XElement? labels)
    {
        var result = new List<XElement>();
        var round = series.Class is "chart:circle" or "chart:ring";
        var (at, count) = (0, series.Values.Places.Count + (Split != null ? 1 : 0));
        var alone = new List<XElement>();
        foreach (var point in series.Element.Elements(H + "data-point"))
        {
            var times = Math.Clamp(OdfUnits.Whole((string?)point.Attribute(H + "repeated")) ?? 1, 1, 1 << 20);
            var named = (string?)point.Attribute(H + "style-name") is { } name ? styles.Find("chart", name) : null;
            var written = (string?)point.Attribute(OdfNs.Loext + "custom-label-field");
            // How far its label was moved from where it would stand, in shares of the chart.
            var (along, down) = (Number((string?)point.Attribute(OdfNs.Loext + "custom-label-pos-x")), Number((string?)point.Attribute(OdfNs.Loext + "custom-label-pos-y")));
            var moved = along == null && down == null ? null : new XElement(C + "layout", new XElement(C + "manualLayout", Value("x", along ?? 0), Value("y", down ?? 0)));
            for (var i = 0; i < times && at < Math.Min(count, 4096); i++, at++)
            {
                if (named == null && !round && !point.HasElements && written == null && moved == null)
                    continue;
                var graphic = Over(series.Graphic, named, "graphic");
                var said = Over(series.Chart, named, "chart");
                var own = named?.Element.Element(OdfNs.Style + "graphic-properties");
                var its = OdfUnits.Color(own?.Attribute(OdfNs.Draw + "fill-color")?.Value) ?? (round && !byOffice ? Palette[at % Palette.Length] : color);
                var offset = Number(Of(said, "pie-offset")) ?? 0;
                var marked = Lined(series.Class) && named?.Element.Element(OdfNs.Style + "chart-properties") is { } marks && marks.Attributes().Any(a => a.Name.LocalName.StartsWith("symbol-", StringComparison.Ordinal));
                if (own != null || round || marked)
                {
                    var made = new XElement(C + "dPt", Value("idx", at));
                    if (series.Class is "chart:bar" or "chart:bubble")
                        made.Add(Value("invertIfNegative", 0));
                    if (Lined(series.Class))
                        made.Add(Marker(said, graphic, series, its));
                    if (series.Class == "chart:bubble" || series.Class != "chart:line" && series.Class != "chart:scatter")
                        made.Add(Value("bubble3D", 0));
                    if (round && offset > 0)
                        made.Add(Value("explosion", (int)Math.Min(offset, 400)));
                    made.Add(SeriesLook(series, graphic, its));
                    result.Add(made);
                }
                if (named != null || point.HasElements || written != null || moved != null)
                {
                    var words = written is { Length: > 0 } ? new XElement("label", new XElement(OdfNs.Text + "p", written)) : point.Element(H + "data-label") is { } label && label.Elements(OdfNs.Text + "p").Any(p => p.Value.Length > 0) ? label : null;
                    if (Label(said, Over(Said(series.Element, "text"), named, "text"), graphic, series, words) is { } one && (words != null || moved != null || !Same(one, labels)))
                        alone.Add(new XElement(C + "dLbl", Value("idx", at), moved, words != null ? Rich("tx", words, Over(Said(series.Element, "text"), named, "text"), null) : null, one.Elements()));
                }
            }
        }
        if (alone.Count > 0 && labels != null)
        {
            labels.AddFirst(alone);
            if (labels.Elements(C + "showVal").FirstOrDefault() == null && labels.Element(C + "delete") == null)
                labels.Add(Shown(false, false, false, false, false));
        }
        return result;

        static bool Same(XElement one, XElement? all) => all != null && XNode.DeepEquals(new XElement("x", one.Elements()), new XElement("x", all.Elements().Where(e => e.Name.LocalName is not ("showLeaderLines" or "leaderLines"))));
    }

    static OdfLook Over(OdfLook look, OdfStyle? style, string kind) => style?.Element.Element(OdfNs.Style + kind + "-properties") is { } own ? look.With(own) : look;

    static XElement[] Shown(bool key, bool value, bool category, bool series, bool percent, bool size = false) =>
        [Value("showLegendKey", key), Value("showVal", value), Value("showCatName", category), Value("showSerName", series), Value("showPercent", percent), Value("showBubbleSize", size)];

    /// <summary>What a series' labels are (c:dLbls), empty where it has none.</summary>
    XElement Labels(Series series, Group group)
    {
        var made = Label(series.Chart, Said(series.Element, "text"), series.Graphic, series, null);
        var result = new XElement(C + "dLbls", made?.Elements());
        if (made != null && series.Class is "chart:circle" or "chart:ring")
            result.Add(Value("showLeaderLines", series.Class == "chart:circle" && Of(series.Chart, "custom-leader-lines") != "false"));
        return result;
    }

    /// <summary>A label's parts after its index; null where nothing is shown.</summary>
    XElement? Label(OdfLook said, OdfLook letters, OdfLook graphic, Series series, XElement? words)
    {
        var number = Of(said, "data-label-number") ?? "none";
        var (category, key, name) = (Yes(said, "data-label-text"), Yes(said, "data-label-symbol"), Yes(said, "data-label-series"));
        if (number == "none" && !category && !name && words == null)
            return null;
        var percent = number is "percentage" or "value-and-percentage";
        var code = percent && number == "percentage" ? Code(series.Element, "percentage-data-style-name") : Code(series.Element);
        var position = Of(said, "label-position") switch
        {
            "center" => "ctr", "inside" => "inEnd", "near-origin" => "inBase", "outside" => "outEnd", "top" or "top-left" or "top-right" => "t", "bottom" or "bottom-left" or "bottom-right" => "b", "left" => "l", "right" => "r", "avoid-overlap" => "bestFit",
            _ => null,
        };
        var stacked = Yes(whole, "stacked") || Yes(whole, "percentage");
        position = series.Class switch
        {
            // Each kind of chart has its own places; one it does not have would make the file unreadable for Office.
            "chart:bar" => Deep ? null : position is "ctr" or "inEnd" or "inBase" ? position : stacked ? null : "outEnd",
            "chart:circle" => position is "ctr" or "inEnd" or "outEnd" or "bestFit" ? position : position == null ? null : "bestFit",
            "chart:line" or "chart:scatter" or "chart:bubble" or "chart:stock" => position is "ctr" or "t" or "b" or "l" or "r" ? position : byOffice ? null : series.Class == "chart:bubble" ? "ctr" : "t",
            _ => null,
        };
        var separator = said.Child(H + "label-separator")?.Element(OdfNs.Text + "p") is { } between ? Plain(between) : byOffice ? null : " ";
        var line = Of(said, "label-stroke") is { } stroke && stroke != "none"
            ? new XElement(C + "spPr", new XElement(A + "noFill"), new XElement(A + "ln", new XAttribute("w", OdfUnits.Emu(OdfUnits.Points(Of(said, "label-stroke-width")) ?? 0)), new XElement(A + "solidFill", OdfPaint.Color(OdfUnits.Color(Of(said, "label-stroke-color")) ?? "000000"))))
            : null;
        var own = Of(said, "link-data-style-to-source") != "true" && code != "General";
        return new XElement(C + "dLbl",
            own ? new XElement(C + "numFmt", new XAttribute("formatCode", code), new XAttribute("sourceLinked", 0)) : null,
            line, words == null ? Letters(letters, Turned(said)) : null, position != null ? Value("dLblPos", position) : null,
            Shown(key, number is "value" or "value-and-percentage" && series.Sizes == null, category, name, percent, !byOffice && series.Sizes != null && number is "value" or "value-and-percentage"), separator is { Length: > 0 } ? new XElement(C + "separator", separator) : null);
    }

    /// <summary>A paragraph's letters without looks: its blanks, tabs and breaks as they are meant.</summary>
    static string Plain(XElement paragraph) => string.Concat(paragraph.DescendantNodes().Select(n => n switch
    {
        XText letters => letters.Value,
        XElement e when e.Name == OdfNs.Text + "s" => new string(' ', Math.Clamp(OdfUnits.Whole((string?)e.Attribute(OdfNs.Text + "c")) ?? 1, 0, 100)),
        XElement e when e.Name == OdfNs.Text + "tab" => "\t",
        XElement e when e.Name == OdfNs.Text + "line-break" => "\n",
        _ => "",
    }));

    XElement? Trendline(XElement curve)
    {
        var said = Said(curve, "chart");
        var type = Of(said, "regression-type") switch { "linear" => "linear", "logarithmic" => "log", "exponential" => "exp", "power" => "power", "polynomial" => "poly", "moving-average" => "movingAvg", _ => null };
        if (type == null)
            return null;
        var equation = curve.Elements().FirstOrDefault(e => e.Name.LocalName == "equation");
        var (shown, squared) = ((string?)equation?.Attribute(H + "display-equation") == "true", (string?)equation?.Attribute(H + "display-r-square") == "true");
        return new XElement(C + "trendline",
            (Of(said, "regression-name") ?? Of(said, "regression-curve-name")) is { Length: > 0 } name ? new XElement(C + "name", name) : null,
            new XElement(C + "spPr", paint.Line(Said(curve, "graphic"), "solid", ends: false)), Value("trendlineType", type),
            type == "poly" ? Value("order", Math.Clamp(OdfUnits.Whole(Of(said, "regression-max-degree")) ?? 2, 2, 6)) : null, type == "movingAvg" ? Value("period", Math.Max(2, OdfUnits.Whole(Of(said, "regression-period")) ?? 2)) : null,
            Number(Of(said, "regression-extrapolate-forward")) is > 0 and var forward ? Value("forward", forward) : null, Number(Of(said, "regression-extrapolate-backward")) is > 0 and var backward ? Value("backward", backward) : null,
            Yes(said, "regression-force-intercept") ? Value("intercept", Number(Of(said, "regression-intercept-value")) ?? 0) : null, Value("dispRSqr", squared), Value("dispEq", shown),
            equation != null && (shown || squared) ? new XElement(C + "trendlineLbl", new XElement(C + "numFmt", new XAttribute("formatCode", Code(equation)), new XAttribute("sourceLinked", 0)), Look(Said(equation, "graphic"), "none", "none"), Letters(Said(equation, "text"), 0)) : null);
    }

    XElement? ErrorBars(Series series, OdfLook said, OdfLook graphic, string direction)
    {
        var category = Of(said, "error-category");
        if (category is null or "none")
            return null;
        var (up, down) = (Yes(said, "error-upper-indicator"), Yes(said, "error-lower-indicator"));
        if (!up && !down)
            return null;
        var values = (direction == "x" ? series.Places : series.Values)?.Places.Select(NumberAt).Where(v => v != null).Select(v => v!.Value).ToList() ?? [];
        static XElement Same(string name, double value) => new(C + name, new XElement(C + "numLit", new XElement(C + "formatCode", "General"), Value("ptCount", 1), new XElement(C + "pt", new XAttribute("idx", 0), new XElement(C + "v", Real(value)))));
        XElement?[] How()
        {
            switch (category)
            {
                case "percentage":
                    return [Value("errValType", "percentage"), Value("noEndCap", 0), Value("val", Number(Of(said, "error-percentage")) ?? 0)];
                case "standard-deviation":
                    return [Value("errValType", "stdDev"), Value("noEndCap", 0), Value("val", 1)];
                case "standard-error":
                    return [Value("errValType", "stdErr"), Value("noEndCap", 0)];
                case "error-margin":
                    // A share of the largest value, the same for all.
                    return [Value("errValType", "fixedVal"), Value("noEndCap", 0), Value("val", (Number(Of(said, "error-margin")) ?? 0) / 100 * (values.Count == 0 ? 0 : values.Max()))];
                case "variance":
                    var mean = values.Count == 0 ? 0 : values.Average();
                    return [Value("errValType", "fixedVal"), Value("noEndCap", 0), Value("val", values.Count == 0 ? 0 : values.Average(v => (v - mean) * (v - mean)))];
                case "cell-range":
                    var (above, below) = (Find(Of(said, "error-upper-range")), Find(Of(said, "error-lower-range")));
                    return [Value("errValType", "cust"), Value("noEndCap", 0), above != null ? Numbers("plus", above, "General") : null, below != null ? Numbers("minus", below, "General") : null];
                default:
                    var (most, least) = (Number(Of(said, "error-upper-limit")) ?? 0, Number(Of(said, "error-lower-limit")) ?? 0);
                    return most == least ? [Value("errValType", "fixedVal"), Value("noEndCap", 0), Value("val", most)] : [Value("errValType", "cust"), Value("noEndCap", 0), Same("plus", most), Same("minus", least)];
            }
        }
        return new XElement(C + "errBars", series.Class is "chart:scatter" or "chart:bubble" ? Value("errDir", direction) : null, Value("errBarType", up && down ? "both" : up ? "plus" : "minus"), How(), new XElement(C + "spPr", paint.Line(graphic, "solid", ends: false)));
    }

    // ---------------------------------------------------------------- the plot

    bool Deep => Yes(whole, "three-dimensional");

    /// <summary>Whether a pie has a second one ("pie") or a bar ("bar") of its last points beside it; null for none.</summary>
    string? Split => (string?)chart.Attribute(OdfNs.Loext + "sub-bar") == "true" ? "bar" : (string?)chart.Attribute(OdfNs.Loext + "sub-pie") == "true" ? "pie" : null;

    XElement? Space()
    {
        var kind = (string?)chart.Attribute(H + "class") ?? "chart:bar";
        next = 0;
        var names = Find((string?)AxisOf("x", false)?.Element(H + "categories")?.Attribute(OdfNs.Table + "cell-range-address"));
        next = 1;
        var all = ReadSeries(kind, names);
        if (all.Count == 0 && names == null)
            return null;
        // Areas one behind the other stand in the file from the front to the back.
        if (!Yes(whole, "stacked") && !Yes(whole, "percentage") && !Deep && all.Count(s => s.Class == "chart:area") > 1)
        {
            var (first, last) = (all.FindIndex(s => s.Class == "chart:area"), all.FindLastIndex(s => s.Class == "chart:area"));
            all.Reverse(first, last - first + 1);
        }
        var leading = all.Exists(s => s.Class == kind) ? kind : all.Count > 0 ? all[0].Class : kind;
        var groups = new List<Group>();
        foreach (var series in all)
        {
            if (groups.Find(g => g.Class == series.Class && g.Second == series.Second) is not { } group)
                groups.Add(group = new Group { Class = series.Class, Second = series.Second, Look = series.Class != leading ? series.Chart : document.Ours && Of(series.Chart, "stacked") != null ? series.Chart : whole });
            group.Series.Add(series);
        }
        // The kinds of areas come before bars, and lines over both, as they are drawn.
        static int Layer(string of) => of switch { "chart:area" => 0, "chart:bar" => 1, _ => 2 };
        groups = [.. groups.OrderBy(g => g.Second).ThenBy(g => Layer(g.Class))];
        if (groups.Count == 0)
            groups.Add(new Group { Class = kind, Second = false, Look = whole });
        var round = groups[0].Class is "chart:circle" or "chart:ring";

        var area = new XElement(C + "plotArea", Layout());
        foreach (var group in groups)
            area.Add(MakeGroup(group));
        if (!round)
        {
            area.Add(MakeAxes(groups, second: false));
            if (groups.Exists(g => g.Second))
                area.Add(MakeAxes(groups, second: true));
        }
        if (plot.Elements().Concat(chart.Elements()).FirstOrDefault(e => e.Name.LocalName == "data-table") is { } table && !round)
        {
            var said = Said(table, "chart");
            area.Add(new XElement(C + "dTable", Value("showHorzBorder", Yes(said, "show-horizontal-border")), Value("showVertBorder", Yes(said, "show-vertical-border")), Value("showOutline", Yes(said, "show-outline")), Value("showKeys", Yes(said, "show-keys")),
                new XElement(C + "spPr", paint.Line(Said(table, "graphic"), "solid", ends: false)), Letters(Said(table, "text"), 0)));
        }
        var wall = plot.Element(H + "wall");
        area.Add(Deep || round ? Look(OdfLook.Empty, "none", "none") : Look(Said(wall, "graphic"), "none", "none"));

        var title = Title(chart.Element(H + "title"), chart.Element(H + "subtitle"));
        var drawn = new XElement(C + "chart", title, Value("autoTitleDeleted", title == null));
        if (Deep)
        {
            drawn.Add(View(groups[0]));
            int Thick(string name) => (int)Math.Clamp(Math.Round(OdfUnits.Points((string?)plot.Element(H + name)?.Attribute(OdfNs.Svg + "width")) ?? 0), 0, 1000);
            drawn.Add(new XElement(C + "floor", Value("thickness", Thick("floor")), Look(Said(plot.Element(H + "floor"), "graphic"), "none", "none")));
            foreach (var side in new[] { "sideWall", "backWall" })
                drawn.Add(new XElement(C + side, Value("thickness", Thick("wall")), round ? Look(OdfLook.Empty, "none", "none") : Look(Said(wall, "graphic"), "none", "none")));
        }
        drawn.Add(area, Legend(all), Value("plotVisOnly", !Yes(whole, "include-hidden-cells")), Value("dispBlanksAs", Of(whole, "treat-empty-cells") switch { "use-zero" => "zero", "ignore" => "span", _ => "gap" }));
        return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A), new XAttribute(XNamespace.Xmlns + "r", R),
            Value("date1904", 0), Value("roundedCorners", document.Ours && chart.Attribute(C + "roundedCorners") != null), drawn, Look(Said(chart, "graphic"), "none", "none"), Letters(Said(chart, "text"), 0));
    }

    /// <summary>Where the axes' box is, in shares of the chart: as the file says it.</summary>
    XElement Layout()
    {
        var result = new XElement(C + "layout");
        var inner = plot.Elements().FirstOrDefault(e => e.Name.LocalName == "coordinate-region");
        var box = inner ?? plot;
        double Share(string name, double of) => of > 0 && OdfUnits.Points((string?)box.Attribute(OdfNs.Svg + name)) is { } at ? at / of : double.NaN;
        var (x, y, w, h) = (Share("x", width), Share("y", height), Share("width", width), Share("height", height));
        if (double.IsNaN(x + y + w + h) || w <= 0.001 || h <= 0.001 || x < -0.5 || y < -0.5 || x > 1 || y > 1)
            return result;
        result.Add(new XElement(C + "manualLayout", inner != null || Deep ? Value("layoutTarget", Deep ? "outer" : "inner") : null, Value("xMode", "edge"), Value("yMode", "edge"), Value("x", Math.Round(x, 6)), Value("y", Math.Round(y, 6)), Value("w", Math.Round(w, 6)), Value("h", Math.Round(h, 6))));
        return result;
    }

    /// <summary>Where a title, legend or label begins; empty where the file says no place.</summary>
    XElement? Placed(XElement element)
    {
        if (width <= 0 || height <= 0 || OdfUnits.Points((string?)element.Attribute(OdfNs.Svg + "x")) is not { } x || OdfUnits.Points((string?)element.Attribute(OdfNs.Svg + "y")) is not { } y)
            return null;
        double? Share(string name, double of) => element.Attributes().FirstOrDefault(a => a.Name.LocalName == name && a.Name.Namespace != OdfNs.Svg || a.Name == OdfNs.Svg + name) is { } a && OdfUnits.Points(a.Value) is > 0 and var length ? Math.Round(length / of, 6) : null;
        var (w, h) = element.Name.LocalName == "legend" ? (Share("width", width), Share("height", height)) : (null, null);
        return new XElement(C + "layout", new XElement(C + "manualLayout", Value("xMode", "edge"), Value("yMode", "edge"), Value("x", Math.Round(x / width, 6)), Value("y", Math.Round(y / height, 6)), w is { } wide ? Value("w", wide) : null, h is { } high ? Value("h", high) : null));
    }

    XElement? Legend(List<Series> all)
    {
        if (chart.Element(H + "legend") is not { } legend || Of(Said(legend, "chart"), "visible") == "false")
            return null;
        // Of a pie the legend lists the points.
        var hidden = all.Where(s => (string?)s.Element.Attribute(OdfNs.Loext + "hide-legend") == "true").Select(s => s.Index).ToList();
        var at = 0;
        foreach (var point in all.Count > 0 && all[0].Class is "chart:circle" or "chart:ring" ? all[0].Element.Elements(H + "data-point") : [])
        {
            var times = Math.Clamp(OdfUnits.Whole((string?)point.Attribute(H + "repeated")) ?? 1, 1, 1 << 16);
            if ((string?)point.Attribute(OdfNs.Loext + "hide-legend") == "true")
                hidden.AddRange(Enumerable.Range(at, times));
            at += times;
        }
        return new XElement(C + "legend", Value("legendPos", (string?)legend.Attribute(H + "legend-position") switch { "start" => "l", "top" => "t", "bottom" => "b", "top-end" => "tr", _ => "r" }),
            hidden.Select(i => new XElement(C + "legendEntry", Value("idx", i), Value("delete", 1))), Placed(legend), Value("overlay", (string?)legend.Attribute(OdfNs.Loext + "overlay") == "true"),
            Look(Said(legend, "graphic"), "none", "none"), Letters(Said(legend, "text"), 0));
    }

    XElement View(Group group)
    {
        var angled = Yes(whole, "right-angled-axes") && group.Class is not ("chart:circle" or "chart:ring");
        var (x, y) = Turn();
        var round = group.Class is "chart:circle" or "chart:ring";
        // A pie lies in the scene as it is seen from above.
        if (round)
            (x, y) = (x + 90, byOffice ? y : Start());
        // The nearer the eye is, the stronger is what is behind made smaller.
        var far = All((string?)plot.Attribute(OdfNs.Dr3d + "vrp"), 3) is { } eye ? Math.Sqrt(eye.Sum(v => v * v)) : 0;
        var perspective = (string?)plot.Attribute(OdfNs.Dr3d + "projection") == "parallel" ? 0 : far < 1 ? 30 : (int)Math.Clamp(Math.Round(4 * Math.Atan(7792.208 * (1 / far - 1 / 200000.0)) * 180 / Math.PI), 0, 240);
        return new XElement(C + "view3D", Value("rotX", (int)Math.Clamp(Math.Round(x), -90, 90)), Value("rotY", (int)(((Math.Round(y) % 360) + 360) % 360)), Value("rAngAx", angled), angled ? null : Value("perspective", perspective));
    }

    static double[]? All(string? text, int count)
    {
        var parts = text?.Trim().Trim('(', ')').Split((char[])[' ', ',', '\t', '\n', '\r'], StringSplitOptions.RemoveEmptyEntries).Take(count).Select(Number).ToList();
        return parts?.Count == count && parts.TrueForAll(p => p != null) ? [.. parts.Select(p => p!.Value)] : null;
    }

    /// <summary>From where a chart in depth is seen: how far above the floor and how far around, in degrees.</summary>
    (double X, double Y) Turn()
    {
        if (All((string?)plot.Attribute(OdfNs.Dr3d + "vpn"), 3) is not { } n || Unit(n) is not { } toward)
            return (15, 20);
        var up = Unit(All((string?)plot.Attribute(OdfNs.Dr3d + "vup"), 3) ?? [0, 1, 0]) ?? [0, 1, 0];
        var right = Unit([up[1] * toward[2] - up[2] * toward[1], up[2] * toward[0] - up[0] * toward[2], up[0] * toward[1] - up[1] * toward[0]]) ?? [1, 0, 0];
        up = [toward[1] * right[2] - toward[2] * right[1], toward[2] * right[0] - toward[0] * right[2], toward[0] * right[1] - toward[1] * right[0]];
        double[] m = [1, 0, 0, 0, 1, 0, 0, 0, 1];
        if ((string?)plot.Attribute(OdfNs.Dr3d + "transform") is { } transform && transform.IndexOf("matrix", StringComparison.Ordinal) is >= 0 and var at && transform.IndexOf('(', at) is >= 0 and var open)
            m = All(transform[(open + 1)..(transform.IndexOf(')', open) is >= 0 and var close ? close : transform.Length)], 9) ?? m;
        // The scene is turned before it is looked at: together both are a turn around the upright axis and one toward the viewer.
        double At(double[] row, int column) => row[0] * m[3 * column] + row[1] * m[3 * column + 1] + row[2] * m[3 * column + 2];
        return (Math.Atan2(At(toward, 1), At(up, 1)) * 180 / Math.PI, -Math.Atan2(At(right, 2), At(right, 0)) * 180 / Math.PI);

        static double[]? Unit(double[] vector) => Math.Sqrt(vector.Sum(v => v * v)) is > 1e-9 and var length ? [.. vector.Select(v => v / length)] : null;
    }

    XElement MakeGroup(Group group)
    {
        var look = group.Look;
        var (stacked, percent) = (Yes(look, "stacked"), Yes(look, "percentage"));
        var how = percent ? "percentStacked" : stacked ? "stacked" : null;
        var series = group.Series.Select(s => MakeSeries(s, group, s.Index)).ToList();
        var first = group.Series.FirstOrDefault();
        var y = Said(AxisOf("y", group.Second) ?? AxisOf("y", false), "chart");
        XElement[] ids = group.Second ? [Value("axId", 103), Value("axId", 104)] : [Value("axId", 101), Value("axId", 102)];
        switch (group.Class)
        {
            case "chart:line":
                return new XElement(C + (Deep ? "line3DChart" : "lineChart"), Value("grouping", how ?? "standard"), Value("varyColors", 0), series, Deep ? null : Value("marker", 1), ids, Deep ? Value("axId", 105) : null);
            case "chart:area":
                return new XElement(C + (Deep ? "area3DChart" : "areaChart"), Value("grouping", how ?? "standard"), Value("varyColors", 0), series, ids, Deep ? Value("axId", 105) : null);
            case "chart:circle":
                if (Split is { } split)
                {
                    var apart = ((string?)chart.Attribute(C + "custSplit"))?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(i => OdfUnits.Whole(i)).OfType<int>().ToList();
                    return new XElement(C + "ofPieChart", Value("ofPieType", split), Value("varyColors", 1), series, Value("gapWidth", (int)Math.Clamp(Number((string?)chart.Attribute(C + "gapWidth")) ?? 100, 0, 500)),
                        Value("splitType", apart != null ? "cust" : "pos"), apart != null ? new XElement(C + "custSplit", apart.Select(i => Value("secondPiePt", i))) : Value("splitPos", OdfUnits.Whole((string?)chart.Attribute(OdfNs.Loext + "split-position")) ?? 2),
                        Value("secondPieSize", (int)Math.Clamp(Number((string?)chart.Attribute(C + "secondPieSize")) ?? 75, 5, 200)), new XElement(C + "serLines"));
                }
                return new XElement(C + (Deep ? "pie3DChart" : "pieChart"), Value("varyColors", 1), series, Deep ? null : Value("firstSliceAng", Start()), Direction());
            case "chart:ring":
                return new XElement(C + "doughnutChart", Value("varyColors", 1), series, Value("firstSliceAng", Start()), Value("holeSize", (int)Math.Clamp(Math.Round(Number(Of(whole, "hole-size")) ?? 50), 1, 90)), Direction());
            case "chart:scatter":
                return new XElement(C + "scatterChart", Value("scatterStyle", "lineMarker"), Value("varyColors", 0), Hidden(series, look), ids);
            case "chart:bubble":
                return new XElement(C + "bubbleChart", Value("varyColors", 0), series, Value("bubbleScale", 100), Value("showNegBubbles", 0), ids);
            case "chart:radar" or "chart:filled-radar":
                var filled = group.Class == "chart:filled-radar" || (byOffice || document.Ours) && group.Series.Exists(s => (s.Graphic[OdfNs.Draw + "fill"] ?? "none") != "none");
                if (filled)
                {
                    foreach (var (made, from) in series.Zip(group.Series))
                        made.Element(C + "spPr")!.ReplaceWith(Look(from.Graphic, "solid", "none", ColorOf(from)));
                }
                return new XElement(C + "radarChart", Value("radarStyle", filled ? "filled" : "marker"), Value("varyColors", 0), series, ids);
            case "chart:stock":
                return new XElement(C + "stockChart", series, new XElement(C + "hiLowLines", new XElement(C + "spPr", paint.Line(Said(plot.Element(H + "stock-range-line"), "graphic"), "solid", ends: false))),
                    Yes(look, "japanese-candle-stick") || group.Series.Count == 4 ? new XElement(C + "upDownBars", Value("gapWidth", 150), Bars("upBars", "stock-gain-marker", "FFFFFF"), Bars("downBars", "stock-loss-marker", "000000")) : null, ids);
            case "chart:surface":
                foreach (var made in series)
                    made.Elements().Where(e => e.Name == C + "dPt" || e.Name == C + "spPr" && byOffice).Remove();
                // Seen from straight above it is a map.
                return new XElement(C + (Deep && Math.Abs(Turn().X) < 89.5 ? "surface3DChart" : "surfaceChart"), Value("wireframe", 0), series, Bands(first), ids, Value("axId", 105));
            default:
                var deep = Deep && Yes(look, "deep") && how == null;
                var bars = new XElement(C + (Deep ? "bar3DChart" : "barChart"), Value("barDir", Yes(whole, "vertical") ? "bar" : "col"), Value("grouping", how ?? (deep ? "standard" : "clustered")), Value("varyColors", 0), series,
                    Value("gapWidth", (int)Math.Clamp(Number(Of(y, "gap-width") ?? Of(whole, "gap-width")) ?? 100, 0, 500)));
                if (!Deep)
                    bars.Add(Value("overlap", (int)Math.Clamp(Number(Of(y, "overlap") ?? Of(whole, "overlap")) ?? (how != null ? 100 : 0), -100, 100)));
                if (!Deep && how != null && Yes(whole, "connect-bars"))
                    bars.Add(new XElement(C + "serLines", new XElement(C + "spPr", new XElement(A + "ln", new XAttribute("w", 0), new XElement(A + "solidFill", OdfPaint.Color("000000"))))));
                bars.Add(ids);
                if (deep)
                    bars.Add(Value("axId", 105));
                else if (Deep)
                    bars.Add(Value("axId", 0));
                return bars;
        }

        XElement Bars(string name, string of, string otherwise) => new(C + name, plot.Element(H + of) is { } marker ? Look(Said(marker, "graphic"), "solid", "solid", otherwise) : Look(OdfLook.Empty, "solid", "solid", otherwise));
    }

    /// <summary>Where a pie begins, in degrees with the clock from the top: files say it against the clock from the right, Office from the top.</summary>
    int Start() => (int)((((byOffice ? 0 : 90) - Math.Round(Number(Of(whole, "angle-offset")) ?? (byOffice ? 0 : 90))) % 360 + 360) % 360);

    /// <summary>The colors of a surface's heights, which stand as points of its first series.</summary>
    XElement? Bands(Series? series)
    {
        var made = series?.Element.Elements(H + "data-point").TakeWhile(p => p.Attribute(H + "style-name") != null).Select((p, i) => new XElement(C + "bandFmt", Value("idx", i), Look(Said(p, "graphic"), "solid", "none", Palette[i % Palette.Length]))).ToList();
        return made is { Count: > 0 } ? new XElement(C + "bandFmts", made) : null;
    }

    /// <summary>A scatter chart without lines has points alone.</summary>
    List<XElement> Hidden(List<XElement> series, OdfLook look)
    {
        if (Of(look, "lines") == "false" && !byOffice)
        {
            foreach (var made in series)
                made.Element(C + "spPr")?.ReplaceWith(new XElement(C + "spPr", new XElement(A + "ln", new XElement(A + "noFill"))));
        }
        return series;
    }

    /// <summary>
    /// A pie that goes against the clock, as OpenDocument's do unless their axis of values is reversed. DrawingML's go with it: this engine
    /// draws it by a remark of its own, which other programs pass over.
    /// </summary>
    XElement? Direction()
    {
        if (byOffice || Yes(Said(AxisOf("y", false), "chart"), "reverse-direction"))
            return null;
        return ChartRemarks.Write("direction", "counterClockwise");
    }

    // ---------------------------------------------------------------- axes

    IEnumerable<XElement> MakeAxes(List<Group> groups, bool second)
    {
        var mine = groups.Where(g => g.Second == second).ToList();
        if (mine.Count == 0)
            mine = groups;
        var kind = mine[0].Class;
        var lying = mine.Exists(g => g.Class == "chart:bar") && Yes(whole, "vertical");
        var numbers = kind is "chart:scatter" or "chart:bubble";
        var (x, y) = (AxisOf("x", second), AxisOf("y", second));
        var (firstId, secondId) = second ? (103, 104) : (101, 102);
        // Second axes stand opposite the first; one the file does not have is there without being seen.
        barred = groups.Exists(g => g.Class is "chart:bar" or "chart:stock");
        var across = Axis(x, numbers ? "valAx" : Dated(x) ? "dateAx" : "catAx", firstId, secondId, lying ? second ? "r" : "l" : second ? "t" : "b", y, second, mine);
        var up = Axis(y, "valAx", secondId, firstId, lying ? second ? "t" : "b" : second ? "r" : "l", x, second, mine);
        yield return across;
        yield return up;
        if (Deep && !second && mine.Exists(g => g.Class is "chart:line" or "chart:area" or "chart:surface" || g.Class == "chart:bar" && Yes(g.Look, "deep") && !Yes(g.Look, "stacked") && !Yes(g.Look, "percentage")) || kind == "chart:surface")
            yield return Axis(AxisOf("z", false), "serAx", 105, firstId, "b", null, second, mine);
    }

    /// <summary>Whether an axis counts days: where it says so, or leaves it open in words and its names are dates.</summary>
    bool Dated(XElement? axis)
    {
        var type = axis?.Attributes().FirstOrDefault(a => a.Name.LocalName == "axis-type")?.Value;
        if (type is null or "text" || axis?.Element(H + "categories") is not { } names || Find((string?)names.Attribute(OdfNs.Table + "cell-range-address")) is not { } cells || cells.Across > 1)
            return false;
        var known = cells.Places.Where(grid.Cells.ContainsKey).ToList();
        if (known.Count == 0 || known.Exists(p => grid.Cells[p].Number == null))
            return false;
        return type == "date" || known.TrueForAll(p => grid.Cells[p].Date) || !byOffice && Days(Code(axis));

        static bool Days(string code) => code.Contains('y', StringComparison.OrdinalIgnoreCase) || code.Contains('d', StringComparison.Ordinal) && code.Contains('m', StringComparison.OrdinalIgnoreCase);
    }

    XElement Axis(XElement? axis, string type, int id, int cross, string side, XElement? other, bool second, List<Group> groups)
    {
        var (said, graphic) = (Said(axis, "chart"), Said(axis, "graphic"));
        var numbers = type == "valAx";
        var hidden = axis == null || Of(said, "visible") == "false";
        var (most, least) = (Number(Of(said, "maximum")), Number(Of(said, "minimum")));
        var logarithmic = Yes(said, "logarithmic");
        // An axis across of numbers begins and ends beside them in LibreOffice, not at zero.
        double? auto = null;
        if (numbers && !byOffice && !document.Ours && !logarithmic && most == null && least == null && side is "b" or "t" && groups[0].Class is "chart:scatter" or "chart:bubble" && Range(groups) is var (from, to, every))
            (least, most, auto) = (from, to, every);
        var result = new XElement(C + type, Value("axId", id),
            new XElement(C + "scaling", numbers && logarithmic ? Value("logBase", Number((string?)axis?.Attribute(C + "logBase")) ?? 10) : null, Value("orientation", Yes(said, "reverse-direction") ? "maxMin" : "minMax"), numbers && most is { } top ? Value("max", top) : null, numbers && least is { } low ? Value("min", low) : null),
            Value("delete", hidden), Value("axPos", side));
        foreach (var (kind, name) in new[] { ("major", "majorGridlines"), ("minor", "minorGridlines") })
        {
            if (axis?.Elements(H + "grid").FirstOrDefault(g => ((string?)g.Attribute(H + "class") ?? "major") == kind) is { } grid)
                result.Add(new XElement(C + name, new XElement(C + "spPr", paint.Line(Said(grid, "graphic"), "solid", ends: false))));
        }
        // The name of a unit stands as a title where an axis has none; for this engine it is remarked what it is.
        var divided = !document.Ours || axis?.Attribute(C + "builtInUnit") is null && axis?.Attribute(C + "custUnit") is null ? null : new XElement(C + "dispUnits",
            axis.Attribute(C + "builtInUnit") is { } known ? Value("builtInUnit", known.Value) : Value("custUnit", axis.Attribute(C + "custUnit")!.Value),
            axis.Attribute(C + "dispUnitsLbl") == null ? null : new XElement(C + "dispUnitsLbl", axis.Element(H + "title") is { } naming && naming.Attribute(C + "dispUnitsLbl") != null ? Letters(Said(naming, "text"), Turned(Said(naming, "chart"))) : null));
        if (axis?.Element(H + "title") is { } title && (divided == null || title.Attribute(C + "dispUnitsLbl") == null))
            // Office does not say that the title of an axis that stands is turned.
            result.Add(Title(title, null, byOffice && side is ("l" or "r") && Said(title, "chart")[OdfNs.Style + "rotation-angle"] == null ? -90 : null));
        var code = divided != null && (string?)axis!.Attribute(C + "formatCode") is { } shown ? shown : Code(axis);
        // The shares of a chart of percentages are written as such.
        if (numbers && groups.Exists(g => Yes(g.Look, "percentage")) && !code.Contains('%', StringComparison.Ordinal))
            code = "0%";
        result.Add(new XElement(C + "numFmt", new XAttribute("formatCode", code), new XAttribute("sourceLinked", Of(said, "link-data-style-to-source") == "true" && byOffice ? 1 : 0)));
        // Ticks stand outside where the file does not say: LibreOffice leaves its usual ones out.
        string Ticks(string which, string otherwise)
        {
            var (inner, outer) = (Of(said, $"tick-marks-{which}-inner"), Of(said, $"tick-marks-{which}-outer"));
            return inner == null && outer == null ? otherwise : (inner == "true", outer == "true") switch { (true, true) => "cross", (true, _) => "in", (_, true) => "out", _ => "none" };
        }
        result.Add(Value("majorTickMark", Ticks("major", byOffice ? "none" : "out")), Value("minorTickMark", Ticks("minor", "none")));
        result.Add(Value("tickLblPos", Of(said, "display-label") == "false" ? "none" : Of(said, "axis-label-position") switch { "outside-start" => "low", "outside-end" => "high", "near-axis-other-side" => "high", _ => "nextTo" }));
        result.Add(new XElement(C + "spPr", paint.Line(graphic, "solid", ends: false)), Letters(Said(axis, "text"), said[OdfNs.Style + "rotation-angle"] == null ? -1000 : Turned(said), Of(said, "direction") == "ttb" || said[OdfNs.Style + "direction"] == "ttb"));
        result.Add(Value("crossAx", cross));
        var place = Of(said, "axis-position");
        // Office says "start" for its own zero; the standard means the beginning of the axis, which only lies elsewhere on one of numbers.
        if (place == "start" && document.Ours && (id is 101 or 103 || groups[0].Class is "chart:scatter" or "chart:bubble"))
            result.Add(Value("crosses", "min"));
        else
            result.Add(place is "end" ? Value("crosses", "max") : place is "start" or null ? Value("crosses", second && place == null ? "max" : "autoZero") : Number(place) is { } at && at != 0 ? Value("crossesAt", at) : Value("crosses", "autoZero"));
        switch (type)
        {
            case "valAx":
                // Bars stand between the ticks; lines and areas begin at the axis, unless something with bars is there too.
                var between = document.Ours ? axis?.Attribute(C + "crossBetween")?.Value != "midCat" : barred || byOffice && groups.Exists(g => g.Class == "chart:line") || Said(other, "chart")[OdfNs.Loext + "major-origin"] == "0.5" || Of(Said(other, "chart"), "tick-mark-position") == "at-labels-between";
                result.Add(Value("crossBetween", groups[0].Class is "chart:scatter" or "chart:bubble" ? "midCat" : between ? "between" : "midCat"));
                if ((Number(Of(said, "interval-major")) ?? auto) is > 0 and var step)
                {
                    result.Add(Value("majorUnit", step));
                    if (Number(Of(said, "interval-minor-divisor")) is > 0 and var parts)
                        result.Add(Value("minorUnit", step / parts));
                }
                result.Add(divided);
                break;
            case "catAx":
                result.Add(Value("auto", 0), Value("lblAlgn", "ctr"), Value("lblOffset", 100));
                if ((byOffice || document.Ours) && OdfUnits.Whole(Of(said, "interval-major")) is > 1 and var names)
                    result.Add(Value("tickLblSkip", Math.Min(names, 65535)), Value("tickMarkSkip", Math.Min(names, 65535)));
                result.Add(Value("noMultiLvlLbl", 0));
                break;
            case "dateAx":
                result.Add(Value("auto", 1), Value("lblOffset", 100));
                if (axis!.Elements().FirstOrDefault(e => e.Name.LocalName == "date-scale") is { } scale)
                {
                    string? Said(string name) => scale.Attributes().FirstOrDefault(a => a.Name.LocalName == name)?.Value;
                    static string? Unit(string? unit) => unit is "days" or "months" or "years" ? unit : null;
                    if (Unit(Said("base-time-unit")) is { } base_)
                        result.Add(Value("baseTimeUnit", base_));
                    foreach (var which in new[] { "major", "minor" })
                    {
                        if (Number(Said(which + "-interval-value")) is > 0 and var units && Unit(Said(which + "-interval-unit")) is { } unit)
                            result.Add(Value(which + "Unit", units), Value(which + "TimeUnit", unit));
                    }
                }
                break;
        }
        return result;
    }

    /// <summary>
    /// Where an axis across begins and ends that nothing is said of, and its step: around the numbers, at a step beyond them where
    /// they come near its end, in ten steps at most (read off the pictures LibreOffice keeps of its charts). Null where it is zero's.
    /// </summary>
    (double From, double To, double Step)? Range(List<Group> groups)
    {
        var values = groups.SelectMany(g => g.Series).SelectMany(s => s.Places?.Places ?? []).Select(NumberAt).Where(v => v != null).Select(v => v!.Value).ToList();
        if (values.Count == 0 || values.Max() - values.Min() is not (> 0 and var range))
            return null;
        for (var power = Math.Floor(Math.Log10(range)) - 1; power < 300; power++)
        {
            foreach (var part in new[] { 1, 2, 5 })
            {
                var step = part * Math.Pow(10, power);
                var (from, to) = (Math.Floor(values.Min() / step + 1e-9), Math.Ceiling(values.Max() / step - 1e-9));
                if (values.Min() / step - from < 0.05)
                    from--;
                if (to - values.Max() / step < 0.05)
                    to++;
                if (to - from <= 10)
                    return (from * step, to * step, step);
            }
        }
        return null;
    }

    // ---------------------------------------------------------------- texts

    /// <summary>By how many degrees with the clock a text is turned that says its angle against it.</summary>
    static double Turned(OdfLook said) => OdfUnits.Degrees(said[OdfNs.Style + "rotation-angle"], 1) is { } angle ? -((angle % 360 + 540) % 360 - 180) : 0;

    XElement BodyOf(double turn, bool stacked)
    {
        // Names nobody turned are turned where they need it.
        var result = new XElement(A + "bodyPr", new XAttribute("rot", Whole((turn is < -180 and > -999 ? turn + 360 : turn) * 60000)));
        if (stacked)
            result.Add(new XAttribute("vert", "wordArtVert"));
        return result;
    }

    /// <summary>How the letters of a legend, axis or label look (c:txPr).</summary>
    XElement Letters(OdfLook look, double turn, bool stacked = false) => new(C + "txPr", BodyOf(turn, stacked), new XElement(A + "lstStyle"),
        new XElement(A + "p", new XElement(A + "pPr", Run(look, "defRPr")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));

    XElement Run(OdfLook look, string name)
    {
        var made = text.Run(A + name, look, null);
        // Sizes nobody says are those of LibreOffice's charts.
        if (look[OdfNs.Fo + "font-size"] == null)
            made.SetAttributeValue("sz", 1000);
        return made;
    }

    XElement? Title(XElement? title, XElement? below, double? turned = null)
    {
        if (title == null && below == null)
            return null;
        var leading = title ?? below!;
        var rich = Rich("tx", leading, Said(leading, "text"), leading, turned ?? Turned(Said(leading, "chart")));
        if (title != null && below != null)
            rich.Element(C + "rich")!.Add(Paragraphs(below, Said(below, "text")));
        return new XElement(C + "title", rich, Placed(leading), Value("overlay", 0), Look(Said(leading, "graphic"), "none", "none"));
    }

    XElement Rich(string name, XElement holder, OdfLook letters, XElement? said, double turn = 0) => new(C + name, new XElement(C + "rich", BodyOf(turn, said != null && Said(said, "chart")[OdfNs.Style + "direction"] == "ttb"), new XElement(A + "lstStyle"), Paragraphs(holder, letters)));

    IEnumerable<XElement> Paragraphs(XElement holder, OdfLook letters)
    {
        foreach (var paragraph in holder.Elements(OdfNs.Text + "p").DefaultIfEmpty(new XElement(OdfNs.Text + "p")))
        {
            var made = new XElement(A + "p", new XElement(A + "pPr", new XAttribute("algn", "ctr"), Run(letters, "defRPr")));
            Runs(paragraph, letters, made);
            yield return made;
        }
    }

    void Runs(XElement holder, OdfLook look, XElement into)
    {
        foreach (var node in holder.Nodes())
        {
            switch (node)
            {
                case XText { Value: { Length: > 0 } letters }:
                    into.Add(new XElement(A + "r", Run(look, "rPr"), new XElement(A + "t", letters)));
                    break;
                case XElement e when e.Name == OdfNs.Text + "span":
                    Runs(e, styles.Find("text", (string?)e.Attribute(OdfNs.Text + "style-name")) is { } style ? styles.Over(look, style, "text", true) : look, into);
                    break;
                case XElement e when e.Name == OdfNs.Text + "line-break":
                    into.Add(new XElement(A + "br", Run(look, "rPr")));
                    break;
                case XElement e when e.Name == OdfNs.Text + "s" || e.Name == OdfNs.Text + "tab":
                    into.Add(new XElement(A + "r", Run(look, "rPr"), new XElement(A + "t", Plain(new XElement("p", new XElement(e))))));
                    break;
            }
        }
    }
}
