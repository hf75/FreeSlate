using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// The values a chart's part keeps of the cells it shows, for programs that have no cells to look at. Excel writes them anew
/// when it saves a workbook whose cells changed, and with them what follows from the cells: whether the names of the points are
/// kept as texts, numbers or several levels, the number formats of the axes, an axis of dates in place of one of words, and
/// names whose cells are hidden or gone, which stand aside in an extension of their series. All of it was measured
/// (questions/make/38-chart-values).
/// </summary>
sealed class ChartCaches
{
    static readonly XNamespace C = ChartMarkup.C;
    static readonly XNamespace C15 = ChartExtensions.C15;

    readonly XElement root;
    readonly Worksheet sheet;
    readonly Workbook book;
    readonly bool visibleOnly;
    readonly bool saving;
    readonly Dictionary<(string Formula, bool Hidden), ChartCells?> read = [];
    bool changed;

    ChartCaches(XElement root, Worksheet sheet, bool saving)
    {
        (this.root, this.sheet, this.saving, book) = (root, sheet, saving, sheet.Workbook);
        visibleOnly = ChartXml.Flag(root.Element(C + "chart"), "plotVisOnly", true);
    }

    /// <summary>
    /// Puts the parts of the charts whose cells changed into the parts to save. A chart none of whose cells changed keeps its
    /// part as it is, and so does one of a pivot table, whose values are the table's, and one of another workbook's cells.
    /// </summary>
    public static void Save(Workbook book, bool names, Dictionary<string, byte[]?> parts)
    {
        var sheets = book.Sheets.Where(s => s.Changed).ToHashSet();
        if (sheets.Count == 0 && !names)
            return;
        foreach (var (part, sheet) in Parts(book))
        {
            XDocument document;
            try
            {
                document = book.Parts.Read(part);
            }
            catch (Exception exception) when (exception is XmlException or InvalidDataException)
            {
                continue;
            }
            if (document.Root is not { } root || !Concerned(root, sheet, sheets, names))
                continue;
            var fresh = new XDocument(document);
            if (Renew(fresh, sheet, true))
                parts[part] = PackageParts.Bytes(fresh);
        }
    }

    /// <summary>The parts of the charts on the workbook's sheets, those in groups and on sheets of their own as well, each with its sheet.</summary>
    static IEnumerable<(string Part, Worksheet Sheet)> Parts(Workbook book)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in book.Sheets.ToList())
        {
            if (sheet.DrawingPart is not { } drawing)
                continue;
            foreach (var relationship in book.Package.Relationships(drawing))
            {
                if (!relationship.External && (relationship.Is("chart") || relationship.Is("chartEx")) && book.Package.Exists(relationship.Target) && seen.Add(relationship.Target))
                    yield return (relationship.Target, sheet);
            }
        }
    }

    /// <summary>Whether a chart shows cells of one of the sheets, or cells by a name that may stand for others now.</summary>
    static bool Concerned(XElement root, Worksheet home, HashSet<Worksheet> sheets, bool names)
    {
        foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "f" or "sqref").Select(e => e.Value).Distinct())
        {
            foreach (var part in ChartValues.Split(formula.Trim('(', ')')))
            {
                var (prefix, address) = ChartValues.SheetOf(part);
                var cells = RangeRef.TryParse(address, out _);
                if (Lost(part) || cells && (prefix == null ? home : home.Workbook.Sheet(prefix)) is { } sheet && sheets.Contains(sheet))
                    return true;
                if (!cells && (names || ChartCells.Of(home, part) is { } named && named.Sheets.Any(sheets.Contains)))
                    return true;
            }
        }
        return false;
    }

    /// <summary>Renews what a chart keeps of its cells; whether that is anything else now.</summary>
    /// <param name="sheet">The sheet the chart lies on, whose names a reference may use.</param>
    /// <param name="saving">
    /// Whether the chart is one for a file: there, names whose cells are hidden or gone stand aside, and stay there after the
    /// file was opened again. In a workbook that is open they come back with their cells (measured both ways).
    /// </param>
    public static bool Renew(XDocument chart, Worksheet sheet, bool saving = false)
    {
        if (chart.Root is not { } root)
            return false;
        if (root.Name.Namespace == ExtendedXml.Cx)
            return Extended(root, sheet);
        // A pivot chart shows its pivot table's values, which the caches keep.
        if (root.Name.Namespace != C || Pivot.PivotCharts.Is(root))
            return false;
        var renewal = new ChartCaches(root, sheet, saving);
        renewal.All();
        return renewal.changed;
    }

    /// <summary>Has the axes tell the number formats of the cells, as a chart of a pivot table whose values were put into it needs it.</summary>
    public static void Formats(XElement chart, Worksheet sheet)
    {
        if (chart.Element(C + "chart")?.Element(C + "plotArea") is { } plot)
            new ChartCaches(chart, sheet, false).Axes(plot);
    }

    void All()
    {
        var plot = root.Element(C + "chart")?.Element(C + "plotArea");
        foreach (var series in root.Descendants().Where(e => e.Name.LocalName == "ser" && (e.Name.Namespace == C || e.Name.Namespace == C15)).ToList())
        {
            var down = Direction(series);
            Name(series);
            Categories(series, "cat", down);
            Categories(series, "xVal", down);
            Numbers(series.Element(C + "val"));
            Numbers(series.Element(C + "yVal"));
            Numbers(series.Element(C + "bubbleSize"));
            Sizes(series);
            foreach (var bars in series.Elements(C + "errBars"))
            {
                Numbers(bars.Element(C + "plus"), true);
                Numbers(bars.Element(C + "minus"), true);
            }
            foreach (var labels in ChartExtensions.All(series, "datalabelsRange").ToList())
                Labels(labels);
            Fields(series);
        }
        foreach (var field in root.Descendants(C15 + "dlblFTEntry").ToList())
            Texts(field, "dlblFieldTableCache");
        foreach (var text in root.Descendants(C + "tx").Where(t => t.Parent!.Name.LocalName != "ser").Elements(C + "strRef").ToList())
            Text(text);
        // What the axes take from the cells says nothing of its own that it changed: in a file it goes with the values.
        if ((changed || !saving) && plot != null)
            Axes(plot);
    }

    /// <summary>Whether a reference leads to cells that were deleted, or to a sheet that was.</summary>
    static bool Lost(string formula) => formula.EndsWith("#REF!", StringComparison.OrdinalIgnoreCase);

    /// <summary>The reference a piece of a chart is filled from, with the cells that are filtered out; null for one with values of its own.</summary>
    public static string? FormulaOf(XElement? holder) => Reference(holder) is { } reference ? Full(reference) : null;

    /// <summary>What a reference names with the cells that are filtered out.</summary>
    public static string? Full(XElement reference) => ChartExtensions.Find(reference, "fullRef")?.Element(C15 + "sqref")?.Value ?? Formula(reference);

    /// <summary>The cells a reference shows.</summary>
    static string? Formula(XElement? reference) => reference?.Element(C + "f")?.Value ?? ChartExtensions.Find(reference, "formulaRef")?.Element(C15 + "sqref")?.Value;

    static XElement? Reference(XElement? holder) => holder?.Elements().FirstOrDefault(e => e.Name.Namespace == C && e.Name.LocalName is "numRef" or "strRef" or "multiLvlStrRef");

    /// <summary>The cells of a reference with their values: those that show, or all.</summary>
    ChartCells? Read(string formula, bool hidden)
    {
        if (!read.TryGetValue((formula, hidden), out var cells))
            read[(formula, hidden)] = cells = ChartCells.Of(sheet, formula)?.Read(!hidden);
        return cells;
    }

    /// <summary>Whether the values of a series run down a column; a single one is as a column.</summary>
    bool Direction(XElement series) =>
        Formula(Reference(series.Element(C + "val") ?? series.Element(C + "yVal"))) is { } values && ChartCells.Of(sheet, values)?.Down is { } down ? down
        : Formula(Reference(series.Element(C + "cat") ?? series.Element(C + "xVal"))) is not { } names || ChartCells.Of(sheet, names)?.Down is not false;

    /// <summary>
    /// The numbers of a series, or of its error bars: a point for each cell that holds something. A text counts as zero, and so
    /// does an error but #N/A, which stands as it is; TRUE is one. A cell of another format than the whole says so. Cells of
    /// hidden rows and columns are left out and the others counted through; where none is left, the reference stands alone. Cells
    /// that were deleted leave one point that is one.
    /// </summary>
    /// <param name="bars">Error bars, which keep no formats.</param>
    void Numbers(XElement? holder, bool bars = false)
    {
        if (Reference(holder) is not { } reference || Formula(reference) is not { } formula)
            return;
        if (Lost(formula))
            Put(reference, "numRef", new XElement(C + "numCache", new XElement(C + "formatCode", "General"), new XElement(C + "ptCount", new XAttribute("val", 1)), Point(0, "1")));
        else if (Read(formula, !visibleOnly) is { } cells)
            Put(reference, "numRef", Numbers(cells, bars));
    }

    /// <summary>Bubbles without sizes of their own are all as large as one another, which the chart says as numbers.</summary>
    void Sizes(XElement series)
    {
        if (series.Parent?.Name.LocalName != "bubbleChart" || Formula(Reference(series.Element(C + "yVal"))) is not { } values || Lost(values) || Read(values, !visibleOnly) is not { } cells
            || series.Element(C + "bubbleSize") is { } had && (had.Element(C + "numLit") is not { } own || own.Elements(C + "pt").Any(p => p.Value != "1") || (int?)ChartXml.Number(own, "ptCount") == cells.Count))
            return;
        ChartXml.Put(series, new XElement(C + "bubbleSize", new XElement(C + "numLit", new XElement(C + "formatCode", "General"), new XElement(C + "ptCount", new XAttribute("val", cells.Count)),
            Enumerable.Range(0, Math.Min(cells.Count, 1 << 16)).Select(i => Point(i, "1")))), ChartXml.Series);
        changed = true;
    }

    static XElement? Numbers(ChartCells cells, bool bars)
    {
        if (cells.Count == 0)
            return null;
        var format = bars ? "General" : cells.Format;
        var cache = new XElement(C + "numCache", new XElement(C + "formatCode", format), new XElement(C + "ptCount", new XAttribute("val", cells.Count)));
        foreach (var held in cells.Filled)
        {
            var point = Point(held.Index, held.Value.Kind switch
            {
                ValueKind.Number => Number(held.Value.Number),
                ValueKind.Logical => held.Value.Logical ? "1" : "0",
                ValueKind.Error when held.Value.Error == CellError.NotAvailable => "#N/A",
                _ => "0",
            });
            if (!bars && held.Format != format)
                point.SetAttributeValue("formatCode", held.Format);
            cache.Add(point);
        }
        return cache;
    }

    static XElement Point(int index, string value) => new(C + "pt", new XAttribute("idx", index), new XElement(C + "v", value));

    /// <summary>
    /// A number as Excel writes it for a chart, and for a cell: one of whole hundredths as these say it (0.05, 4.3), any other
    /// with seventeen digits (0.33333333333333331, 1.67E-2, 1234567.8910000001) and from 1E+16 on with an exponent. All but
    /// two of the 1,796 different numbers of charts in 256 workbooks Excel saved read so.
    /// </summary>
    public static string Number(double value)
    {
        var hundredths = value * 100;
        if (Math.Abs(hundredths) < 1 << 29 && hundredths == Math.Truncate(hundredths))
            return ((decimal)hundredths / 100).ToString("0.##", CultureInfo.InvariantCulture);
        var text = Xlsb.Markup.Number(value);
        // The one layout goes a digit further before it turns to an exponent.
        return Math.Abs(value) >= 1e16 && !text.Contains('E') && double.IsFinite(value) ? Exponent(text) : text;
    }

    static string Exponent(string digits)
    {
        var (sign, whole) = digits[0] == '-' ? ("-", digits[1..]) : ("", digits);
        var rest = whole[1..].TrimEnd('0');
        return $"{sign}{whole[0]}{(rest.Length > 0 ? "." + rest : "")}E+{(whole.Length - 1).ToString(CultureInfo.InvariantCulture)}";
    }

    /// <summary>
    /// What names the points, or their x values. One text among the cells makes them all texts, each as its cell shows it, up to
    /// the last that is not empty; without any they are numbers, whether the cells hold numbers, dates, TRUE, errors or nothing.
    /// Several lines beside one another are levels, the innermost first. Where the line that holds the names is hidden, and
    /// where its cells are gone, they stand aside.
    /// </summary>
    void Categories(XElement series, string name, bool down)
    {
        var holder = series.Element(C + name);
        var aside = name == "cat" ? AsideOf(series, "cat") : null;
        if (Reference(holder ?? aside) is not { } reference || Formula(reference) is not { } formula)
            return;
        var cells = Lost(formula) ? null : ChartCells.Of(sheet, formula);
        if (cells == null && !Lost(formula))
            return;
        down = cells == null || cells.IsBlock ? down : cells.Down ?? down;
        var lines = cells == null ? [] : Enumerable.Range(0, Math.Min(cells.Lines(down), 1 << 8)).Where(line => !visibleOnly || !cells.Hides(down, line)).ToList();
        if (lines.Count == 0 || cells == null)
        {
            if (saving && holder != null && name == "cat")
                Aside(series, holder, reference, formula, null);
            else
                Put(reference, reference.Name.LocalName, null);
            return;
        }
        if (lines.Count > 1)
        {
            var levels = lines.Select(line => cells.Read(visibleOnly, down, line)).ToList();
            Put(reference, "multiLvlStrRef", levels[0].Count == 0 ? null : new XElement(C + "multiLvlStrCache", new XElement(C + "ptCount", new XAttribute("val", levels.Max(Named))),
                Enumerable.Reverse(levels).Select(level => new XElement(C + "lvl", Texts(level)))));
            return;
        }
        var only = cells.Lines(down) > 1 ? cells.Read(visibleOnly, down, lines[0]) : Read(formula, !visibleOnly)!;
        if (only.Count == 0)
            Put(reference, reference.Name.LocalName, null);
        // One level of several is words, also where it holds years, and has a place for each cell.
        else if (ChartExtensions.Find(reference, "levelRef") != null)
            Put(reference, "strRef", new XElement(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", only.Count)), Texts(only)));
        else if (only.HasText)
            Put(reference, "strRef", new XElement(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", Named(only))), Texts(only)));
        else
            Put(reference, "numRef", Numbers(only, false));
    }

    /// <summary>The points of cells as texts, as the cells show them; none for an empty text.</summary>
    IEnumerable<XElement> Texts(ChartCells cells) => cells.Filled.Select(h => (h.Index, Text: ChartCells.Text(h, book))).Where(t => t.Text.Length > 0).Select(t => Point(t.Index, t.Text));

    /// <summary>The number of names up to the last that says something.</summary>
    static int Named(ChartCells cells) => cells.Filled.FindLast(h => h.Value.Kind != ValueKind.Text || h.Value.Text.Length > 0) is { Format: not null } last ? last.Index + 1 : 0;

    /// <summary>The name of a series: the texts of its cells with blanks between them, those of hidden cells as well.</summary>
    void Name(XElement series)
    {
        var holder = series.Element(C + "tx");
        if (Reference(holder ?? AsideOf(series, "tx")) is not { } reference || Formula(reference) is not { } formula)
            return;
        if (Lost(formula))
        {
            if (saving && holder != null)
                Aside(series, holder, reference, formula, Gone());
            return;
        }
        if (Read(formula, true) is not { } cells)
            return;
        var said = string.Join(" ", cells.Filled.Select(h => ChartCells.Text(h, book)).Where(t => t.Length > 0));
        Put(reference, "strRef", new XElement(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", 1)), said.Length > 0 ? Point(0, said) : null));
    }

    /// <summary>What stands for the text of a cell that was deleted.</summary>
    static XElement Gone() => new(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", 1)), Point(0, "#REF!"));

    /// <summary>A title, or the text of a label, that shows cells: a point for each cell.</summary>
    void Text(XElement reference)
    {
        if (Formula(reference) is not { } formula)
            return;
        if (Lost(formula))
            Put(reference, "strRef", Gone());
        else if (Read(formula, true) is { } cells)
            Put(reference, "strRef", new XElement(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", cells.Count)), Texts(cells)));
    }

    /// <summary>The cells whose texts are the labels of a series: those that show; without any the reference stands alone.</summary>
    void Labels(XElement range) => Texts(range, "dlblRangeCache");

    /// <summary>What a label can say after the texts of cells, as the file names it, with the field that says it and what stands in it until a program fills it.</summary>
    static readonly (string Shown, string Type, string Text)[] Said =
    [
        ("showSerName", "SERIESNAME", "[SERIES NAME]"), ("showCatName", "CATEGORYNAME", "[CATEGORY NAME]"), ("showVal", "VALUE", "[VALUE]"), ("showPercent", "PERCENTAGE", "[PERCENTAGE]"), ("showBubbleSize", "BUBBLESIZE", "[BUBBLE SIZE]"),
    ];

    /// <summary>
    /// Labels with the texts of cells are written out for versions that know none: a label of fields for each point that has
    /// none of its own. The text of the cell comes first, also where the cell says nothing, unless none of them says anything.
    /// </summary>
    void Fields(XElement series)
    {
        foreach (var labels in series.Elements(C + "dLbls").ToList())
        {
            var had = labels.Elements(C + "dLbl").Where(l => ChartExtensions.Find(l, "xForSave") != null).ToList();
            var wanted = new List<XElement>();
            if (ChartExtensions.Flag(labels, "showDataLabelsRange"))
            {
                var own = labels.Elements(C + "dLbl").Except(had).Select(l => (int)(ChartXml.Number(l, "idx") ?? -1)).ToHashSet();
                var texts = ChartExtensions.Find(series, "datalabelsRange")?.Element(C15 + "dlblRangeCache")?.Element(C + "pt") != null;
                var count = (int)Math.Min(ChartXml.Number((series.Element(C + "val") ?? series.Element(C + "yVal"))?.Elements().Elements().FirstOrDefault(e => e.Name.LocalName == "numCache"), "ptCount") ?? 0, 1 << 12);
                var points = series.Parent?.Name.LocalName is "scatterChart" or "bubbleChart";
                var others = Said.Where(s => ChartXml.Flag(labels, s.Shown, !book.Office2007)).Select(s => points && s.Type == "CATEGORYNAME" ? ("XVALUE", "[X VALUE]") : points && s.Type == "VALUE" ? ("YVALUE", "[Y VALUE]") : (s.Type, s.Text)).ToList();
                var number = (int)(ChartXml.Number(series, "idx") ?? 0);
                for (var point = 0; point < count; point++)
                {
                    if (own.Contains(point))
                        continue;
                    List<(string Type, string Text)> fields = texts || others.Count == 0 ? [("CELLRANGE", "[CELLRANGE]"), .. others] : others;
                    wanted.Add(Field(labels, number, point, fields));
                }
            }
            if (had.Count == wanted.Count && had.Zip(wanted).All(p => Signature(p.First) == Signature(p.Second)))
                continue;
            had.ForEach(l => l.Remove());
            foreach (var label in wanted)
            {
                if (labels.Elements(C + "dLbl").LastOrDefault(l => ChartXml.Number(l, "idx") < ChartXml.Number(label, "idx")) is { } before)
                    before.AddAfterSelf(label);
                else
                    labels.AddFirst(label);
            }
            changed = true;
        }

        // What a label for older versions says, whatever its language and its numbers.
        static string Signature(XElement label) => string.Join("|", label.Descendants().Select(e => e.Name.LocalName switch
        {
            "fld" => (string?)e.Attribute("type"), "t" when e.Parent!.Name.LocalName == "r" => e.Value, "idx" or "dLblPos" or "separator" or "showVal" or "showLegendKey" => e.Name.LocalName + e.Value + (string?)e.Attribute("val"), _ => null,
        }).Where(s => s != null));
    }

    XElement Field(XElement labels, int series, int point, List<(string Type, string Text)> fields)
    {
        XNamespace a = ChartMarkup.A;
        // The labels of a pie say one thing beneath the other.
        var between = labels.Element(C + "separator")?.Value ?? (labels.Parent?.Parent?.Name.LocalName is "pieChart" or "pie3DChart" or "ofPieChart" or "doughnutChart" ? "\n" : book.Culture.ListSeparator + " ");
        var paragraph = new XElement(a + "p");
        XElement Look(string name, bool more) => new(a + name, new XAttribute("lang", "en-US"), more ? new XAttribute("baseline", "0") : null);
        for (var i = 0; i < fields.Count; i++)
        {
            if (i > 0)
                paragraph.Add(new XElement(a + "r", Look("rPr", true), new XElement(a + "t", between)));
            var id = new Guid(0x4C46534C, (short)series, (short)i, BitConverter.GetBytes((long)point));
            paragraph.Add(new XElement(a + "fld", new XAttribute("id", id.ToString("B").ToUpperInvariant()), new XAttribute("type", fields[i].Type), Look("rPr", i > 0), new XElement(a + "pPr"), new XElement(a + "t", fields[i].Text)));
        }
        paragraph.Add(Look("endParaRPr", fields.Count > 1));
        var made = new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", point)), new XElement(C + "tx", new XElement(C + "rich", new XElement(a + "bodyPr"), new XElement(a + "lstStyle"), paragraph)));
        foreach (var piece in labels.Elements().Where(e => e.Name.LocalName is "dLblPos" or "showLegendKey" or "showVal" or "showCatName" or "showSerName" or "showPercent" or "showBubbleSize" or "separator"))
            made.Add(new XElement(piece));
        ChartExtensions.PutLabel(made, new XElement(C15 + "dlblFieldTable"));
        ChartExtensions.SetLabel(made, "xForSave", true);
        ChartExtensions.SetLabel(made, "showDataLabelsRange", true);
        return made;
    }

    /// <summary>Renews the texts of the cells an extension names, in a cache of its own name.</summary>
    void Texts(XElement holder, string cache)
    {
        if (holder.Element(C15 + "f") is not { } reference || Lost(reference.Value) && cache != "dlblRangeCache")
            return;
        var cells = Lost(reference.Value) ? null : Read(reference.Value, cache != "dlblRangeCache" || !visibleOnly);
        if (cells == null && !Lost(reference.Value))
            return;
        var fresh = cells is not { Count: > 0 } ? null : new XElement(C15 + cache, new XElement(C + "ptCount", new XAttribute("val", cells.Count)), Texts(cells));
        var had = holder.Element(C15 + cache);
        if (Same(had, fresh))
            return;
        had?.Remove();
        if (fresh != null)
            reference.AddAfterSelf(fresh);
        changed = true;
    }

    static string Title(string piece) => piece == "tx" ? "filteredSeriesTitle" : "filteredCategoryTitle";

    /// <summary>The piece of a series that stands aside: its name (tx) or the names of its points (cat).</summary>
    public static XElement? AsideOf(XElement series, string piece) => ChartExtensions.Find(series, Title(piece))?.Element(C15 + piece);

    /// <summary>Lets go of a piece that stands aside, for another in its place.</summary>
    public static void Release(XElement series, string piece) => ChartExtensions.Remove(series, Title(piece));

    /// <summary>Puts the names of the points or the name of a series aside, as if nobody wanted to see them.</summary>
    public static void PutAside(XElement series, XElement holder)
    {
        if (Reference(holder) is { } reference && Full(reference) is { } formula)
            Aside(series, holder.Name.LocalName, holder, reference, formula, reference.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Cache", StringComparison.Ordinal)));
    }

    /// <summary>Takes the names of the points or of the series out of the chart into an extension of the series, where they wait for their cells.</summary>
    void Aside(XElement series, XElement holder, XElement reference, string formula, XElement? cache)
    {
        Aside(series, holder.Name.LocalName, holder, reference, formula, cache);
        changed = true;
    }

    static void Aside(XElement series, string piece, XElement holder, XElement reference, string formula, XElement? cache)
    {
        holder.Remove();
        Release(series, piece);
        if (cache?.Parent != null)
            cache.Remove();
        var made = ChartExtensions.Made(new XElement(C15 + Title(piece), new XElement(C15 + piece,
            new XElement(reference.Name, new XElement(C + "extLst", ChartExtensions.Made(new XElement(C15 + "formulaRef", new XElement(C15 + "sqref", formula)))), cache))));
        var extensions = ChartExtensions.List(series);
        if (piece == "cat" && extensions.Elements(C + "ext").FirstOrDefault(e => e.Element(C15 + "filteredSeriesTitle") != null) is { } before)
            before.AddAfterSelf(made);
        else
            extensions.AddFirst(made);
    }

    /// <summary>Gives a reference its values, where they are any others than those it has.</summary>
    /// <param name="type">What the reference is now: numRef, strRef or multiLvlStrRef.</param>
    void Put(XElement reference, string type, XElement? cache)
    {
        var had = reference.Elements().Where(e => e.Name.Namespace == C && e.Name.LocalName.EndsWith("Cache", StringComparison.Ordinal)).ToList();
        if (reference.Name.LocalName == type && Same(had.FirstOrDefault(), cache))
            return;
        had.Remove();
        reference.Name = C + type;
        if (cache != null && reference.Element(C + "f") is { } formula)
            formula.AddAfterSelf(cache);
        else if (cache != null)
            reference.Add(cache);
        changed = true;
    }

    /// <summary>Whether two sets of kept values say the same: numbers may be written in other ways.</summary>
    static bool Same(XElement? had, XElement? fresh)
    {
        if (had == null || fresh == null)
            return had == fresh;
        if (had.Name != fresh.Name)
            return false;
        if (!fresh.HasElements)
            return !had.HasElements && (had.Value == fresh.Value || fresh.Name.LocalName == "v" && SameNumber(had.Value, fresh.Value)) && (string?)had.Attribute("val") == (string?)fresh.Attribute("val");
        if ((string?)had.Attribute("idx") != (string?)fresh.Attribute("idx") || (string?)had.Attribute("formatCode") != (string?)fresh.Attribute("formatCode"))
            return false;
        using var left = had.Elements().Where(e => e.Name.LocalName != "extLst").GetEnumerator();
        using var right = fresh.Elements().GetEnumerator();
        while (true)
        {
            var (more, another) = (left.MoveNext(), right.MoveNext());
            if (!more || !another)
                return more == another;
            if (!Same(left.Current, right.Current))
                return false;
        }
    }

    static bool SameNumber(string had, string fresh) =>
        double.TryParse(had, NumberStyles.Float, CultureInfo.InvariantCulture, out var a) && double.TryParse(fresh, NumberStyles.Float, CultureInfo.InvariantCulture, out var b)
        && (a == b || Math.Abs(a - b) <= 1e-14 * Math.Max(Math.Abs(a), Math.Abs(b)));

    /// <summary>
    /// What the axes take from the cells: the number format of the first cell of the first series, where they are to have that of
    /// the cells, and the sort of the axis of the names, where Excel is to choose it: one of dates where all cells hold dates.
    /// </summary>
    void Axes(XElement plot)
    {
        var groups = plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName)).ToList();
        foreach (var each in plot.Elements().Where(e => e.Name.LocalName is "catAx" or "dateAx" or "valAx").ToList())
        {
            var (axis, id) = (each, ChartXml.Val(each, "axId"));
            var mine = groups.Where(g => g.Elements(C + "axId").Any(a => (string?)a.Attribute("val") == id)).ToList();
            if (ChartXml.Ordered(mine).FirstOrDefault() is not { } first)
            {
                // Where all series are filtered out, or gone, no cells say how its numbers look; parts of a whole are percents all the same.
                if (mine.Count > 0 && !(ChartXml.Val(mine[0], "grouping") == "percentStacked" && axis.Name.LocalName == "valAx") && axis.Element(C + "numFmt") is { } linked && SheetSections.Flag(linked, "sourceLinked", false))
                    linked.Remove();
                continue;
            }
            // The first of the two axes a group names is that of the names, or of the x values.
            var words = axis.Name.LocalName != "valAx";
            var along = words || mine[0].Name.LocalName is "scatterChart" or "bubbleChart" && ChartXml.Val(mine[0], "axId") == id;
            var holder = along ? first.Element(C + "cat") ?? first.Element(C + "xVal") : first.Element(C + "val") ?? first.Element(C + "yVal");
            var reference = Reference(holder);
            if (reference == null && holder != null)
                continue;
            var numbers = reference?.Name.LocalName == "numRef";
            var cells = Formula(reference) is { } formula && !Lost(formula) ? Read(formula, !visibleOnly) : null;
            if (numbers && cells == null && !Lost(Formula(reference)!))
                continue;
            if (words && ChartXml.Flag(axis, "auto", !book.Office2007) && mine[0].Name.LocalName != "radarChart")
                axis = numbers && cells != null && cells.AreDates ? Turn(axis, true, UnitOf(cells)) : Turn(axis, false);
            var format = axis.Element(C + "numFmt");
            // Parts of a whole are percents, whatever the cells are.
            if (format != null && !SheetSections.Flag(format, "sourceLinked", false) || !along && ChartXml.Val(mine[0], "grouping") == "percentStacked")
                continue;
            // An axis has no format where nothing shows, or where words stand for the x values of points. Names somebody put
            // aside, which keep their texts there, leave it one, those of hidden cells do not.
            if (reference == null ? !words || AsideOf(first, "cat")?.Descendants(C + "pt").Any() != true : cells is { Count: 0 } || along && cells == null || !words && !numbers)
                format?.Remove();
            else
            {
                if (format == null)
                    ChartXml.Put(axis, format = new XElement(C + "numFmt", new XAttribute("formatCode", ""), new XAttribute("sourceLinked", "1")), ChartXml.Axis);
                format.SetAttributeValue("formatCode", numbers && cells != null ? cells.FirstFormat : "General");
            }
        }
    }

    /// <summary>What an axis of dates counts by itself: days, or months or years where no two dates lie closer together (measured: vbaexcel3/12, Dates).</summary>
    public static AxisTimeUnit UnitOf(IEnumerable<double> days)
    {
        // Two points of one day lie no day apart, so that they are days (measured: vbaexcel3/12, Spans).
        var sorted = days.Select(Math.Floor).Order().ToList();
        var least = sorted.Zip(sorted.Skip(1), (a, b) => b - a).DefaultIfEmpty(1).Min();
        return least < 28 ? AxisTimeUnit.Days : least < 365 ? AxisTimeUnit.Months : AxisTimeUnit.Years;
    }

    public static AxisTimeUnit UnitOf(ChartCells cells) => UnitOf(cells.Filled.Where(h => h.Value.Kind == ValueKind.Number).Select(h => h.Value.Number));

    /// <summary>Makes an axis one of dates or one of words: the settings the other sort alone has go.</summary>
    public static XElement Turn(XElement axis, bool dates, AxisTimeUnit unit = AxisTimeUnit.Days)
    {
        if (dates == (axis.Name.LocalName == "dateAx"))
            return axis;
        var made = new XElement(C + (dates ? "dateAx" : "catAx"), axis.Attributes(), axis.Elements());
        axis.ReplaceWith(made);
        foreach (var name in dates ? new[] { "lblAlgn", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl" } : ["baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit"])
            made.Elements(C + name).Remove();
        if (dates)
            ChartXml.Set(made, "baseTimeUnit", unit switch { AxisTimeUnit.Months => "months", AxisTimeUnit.Years => "years", _ => "days" }, ChartXml.Axis);
        else
        {
            ChartXml.Set(made, "lblAlgn", "ctr", ChartXml.Axis);
            ChartXml.Set(made, "noMultiLvlLbl", "0", ChartXml.Axis);
        }
        return made;
    }

    /// <summary>
    /// The charts of the newer kinds keep no values where their cells are the workbook's, only the texts of names and titles
    /// beside the cells they stand in.
    /// </summary>
    static bool Extended(XElement root, Worksheet sheet)
    {
        var changed = false;
        foreach (var data in root.Descendants(ExtendedXml.Cx + "txData").ToList())
        {
            if (data.Element(ExtendedXml.Cx + "f") is not { } formula || data.Element(ExtendedXml.Cx + "v") is not { } text
                || ExtendedNames.Resolve(sheet.Workbook, formula.Value) is not { } reference || ChartValues.Shown(sheet, reference) is not { } said || said == text.Value)
                continue;
            text.Value = said;
            ExtendedXml.WriteOut(data.Parent!.Parent!);
            changed = true;
        }
        return changed;
    }
}
