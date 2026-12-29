using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Charts;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The values a chart's series, categories and linked texts take from their cells, put into the caches the chart
/// renderer draws from (c:numCache, c:strCache). Excel draws a chart from its cells, not from the values the file keeps
/// of them, and leaves out the cells of hidden rows and columns unless the chart shows them (c:plotVisOnly): a chart
/// without caches and one whose caches say other values print alike (tests/corpus/xlsx/print/d-charts). A reference
/// the workbook cannot resolve (another workbook, a name that calculates its range) keeps the file's cache, and so do
/// the references of a pivot chart.
/// </summary>
static class ChartValues
{
    static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    /// <summary>More cells than a chart is given values of: a reference to whole columns ends with the sheet's last row.</summary>
    const int MostCells = 1 << 16;

    /// <summary>Fills the caches of the references of a chart part that name cells of the workbook.</summary>
    /// <param name="sheet">The sheet the chart lies on, whose names a reference may use.</param>
    /// <param name="all">Whether hidden cells count too, for one that wants to know what the chart has rather than what it shows.</param>
    public static void Fill(XDocument chart, Worksheet sheet, bool all = false)
    {
        // A pivot chart shows its pivot table's values, which the caches keep (poi's WithChartSheet).
        if (chart.Root is not { } root || root.Element(C + "pivotSource") != null)
            return;
        var visibleOnly = !all && (root.Element(C + "chart")?.Element(C + "plotVisOnly") is not { } only || only.Attribute("val")?.Value is not ("0" or "false"));
        // A series of a hidden column or row is no part of the chart, unless all are such.
        var series = visibleOnly ? root.Descendants(C + "ser").ToList() : [];
        var unseen = series.Where(s => (s.Element(C + "val") ?? s.Element(C + "yVal"))?.Descendants(C + "f").FirstOrDefault()?.Value is { } values && ChartCells.Of(sheet, values) is { IsHidden: true }).ToList();
        if (unseen.Count < series.Count)
            unseen.ForEach(s => s.AddAnnotation(new Pptx.Charts.Unseen()));
        foreach (var source in root.Descendants().Where(e => e.Name == C + "numRef" || e.Name == C + "strRef").ToList())
        {
            if (source.Element(C + "f") is not { } formula || Referenced(sheet, formula.Value, visibleOnly) is not { } cells)
                continue;
            // Names are numbers or texts as their cells are, whatever the file calls them (measured: dates called texts lie on an axis of dates).
            if (source.Parent?.Name == C + "cat" && cells.Exists(c => c.Sheet[c.Row, c.Column].Kind != ValueKind.Empty))
                source.Name = C + (cells.TrueForAll(c => c.Sheet[c.Row, c.Column].Kind is ValueKind.Number or ValueKind.Empty) ? "numRef" : "strRef");
            var cache = source.Name == C + "numRef" ? Numbers(cells) : Texts(cells, source.Parent?.Name == C + "tx");
            source.Element(C + "numCache")?.Remove();
            source.Element(C + "strCache")?.Remove();
            formula.AddAfterSelf(cache);
        }
        foreach (var source in root.Descendants(C + "multiLvlStrRef").ToList())
        {
            if (source.Element(C + "f") is not { } formula || Referenced(sheet, formula.Value, visibleOnly) is not { Count: > 0 } cells)
                continue;
            source.Element(C + "multiLvlStrCache")?.Remove();
            formula.AddAfterSelf(Levels(cells, source.Ancestors(C + "ser").FirstOrDefault()));
        }
        // An x that became a text makes texts of all of them, and numbers alone are numbers again.
        foreach (var source in root.Descendants(C + "xVal").Elements().Where(s => s.Name == C + "numRef" || s.Name == C + "strRef").ToList())
        {
            if (source.Element(C + "f") is not { } formula || Referenced(sheet, formula.Value, visibleOnly) is not { Count: > 0 } cells)
                continue;
            var words = cells.Any(c => c.Sheet[c.Row, c.Column] is { Kind: ValueKind.Text, Text.Length: > 0 });
            if (words != (source.Name == C + "strRef"))
                source.ReplaceWith(new XElement(C + (words ? "strRef" : "numRef"), new XElement(C + "f", formula.Value), words ? Texts(cells, false) : Numbers(cells)));
        }
        // Labels that show cells: a cell for each point, and those named in the text of a label.
        foreach (var source in root.Descendants(ChartExtensions.C15 + "f").Where(f => f.Parent?.Name.LocalName is "datalabelsRange" or "dlblFTEntry").ToList())
        {
            if (Referenced(sheet, source.Value, visibleOnly) is not { } cells)
                continue;
            var texts = Texts(cells, false);
            if (source.Parent!.Name.LocalName == "datalabelsRange")
            {
                source.Parent.Elements(ChartExtensions.C15 + "dlblRangeCache").Remove();
                source.AddAfterSelf(new XElement(ChartExtensions.C15 + "dlblRangeCache", texts.Elements()));
            }
            else if (source.Ancestors(C + "dLbl").FirstOrDefault()?.Descendants(Ns.A + "fld").FirstOrDefault(f => (string?)f.Attribute("id") == source.Parent.Element(ChartExtensions.C15 + "txfldGUID")?.Value)?.Element(Ns.A + "t") is { } shown)
                shown.Value = texts.Element(C + "pt")?.Element(C + "v")?.Value ?? "";
        }
        // How many points stand beside a pie is told where Excel is left to choose: a third of them (ChartGroup.Second).
        foreach (var pie in root.Descendants(C + "ofPieChart").Where(p => p.Element(C + "splitPos") == null && ChartXml.Val(p, "splitType") is null or "auto" or "pos").ToList())
            ChartXml.Set(pie, "splitPos", ChartXml.Text(ChartGroup.Second(pie).Count), ChartXml.Group);
    }

    /// <summary>What the cells of a reference show, as a title and the name of a series take it; null for a reference that names no cells.</summary>
    internal static string? Shown(Worksheet sheet, string reference) =>
        Referenced(sheet, reference, false) is { } cells ? Texts(cells, true).Element(C + "pt")?.Element(C + "v")?.Value ?? "" : null;

    /// <summary>
    /// Texts of several levels: the lines of names beside the values, the innermost first. The values lie along them in a
    /// column (their names in columns) or in a row (theirs in rows).
    /// </summary>
    static XElement Levels(List<(Worksheet Sheet, int Row, int Column)> cells, XElement? series)
    {
        var values = (series?.Element(C + "val") ?? series?.Element(C + "yVal"))?.Descendants(C + "f").FirstOrDefault()?.Value;
        var along = values == null || !RangeRef.TryParse(SheetOf(Split(values)[0]).Address, out var range) || range.LastRow > range.Row || range.IsSingleCell;
        var lines = cells.GroupBy(c => along ? c.Column : c.Row).OrderByDescending(g => g.Key).Select(g => g.ToList()).ToList();
        var cache = new XElement(C + "multiLvlStrCache", new XElement(C + "ptCount", new XAttribute("val", lines[0].Count)));
        foreach (var line in lines)
            cache.Add(new XElement(C + "lvl", Texts(line, false).Elements(C + "pt")));
        return cache;
    }

    /// <summary>
    /// A cache of numbers: the first cell's number format, a point for each cell with a value, which says its own format where
    /// that is another one, since labels, names and the table beneath a chart show it (measured). A text counts as zero
    /// and so does an error other than #N/A, an entity and a picture, as Excel plots them, TRUE as one; an empty cell and
    /// #N/A give no point.
    /// </summary>
    static XElement Numbers(List<(Worksheet Sheet, int Row, int Column)> cells)
    {
        var codes = new Dictionary<int, string>();
        string Code((Worksheet Sheet, int Row, int Column) cell)
        {
            var style = cell.Sheet.StyleIndex(cell.Row, cell.Column);
            if (!codes.TryGetValue(style, out var code))
                codes[style] = code = cell.Sheet.Style(cell.Row, cell.Column).NumberFormatCode;
            return code;
        }
        var format = cells.Count > 0 ? Code(cells[0]) : "General";
        var cache = new XElement(C + "numCache", new XElement(C + "formatCode", format), new XElement(C + "ptCount", new XAttribute("val", cells.Count)));
        for (var k = 0; k < cells.Count; k++)
        {
            var (sheet, row, column) = cells[k];
            var value = sheet[row, column];
            double? number = value.Kind switch
            {
                ValueKind.Number or ValueKind.Logical => value.Number,
                ValueKind.Empty => null,
                ValueKind.Error when value.Error == CellError.NotAvailable => null,
                _ => 0,
            };
            if (number is not { } plotted)
                continue;
            var point = Point(k, plotted.ToString("R", CultureInfo.InvariantCulture));
            if (Code(cells[k]) is var own && own != format)
                point.SetAttributeValue("formatCode", own);
            cache.Add(point);
        }
        return cache;
    }

    /// <summary>
    /// A cache of texts: each cell's value as the cell shows it, a picture as its alternative text, a check box as its logical
    /// value; a series' name is the texts of its cells in one.
    /// </summary>
    static XElement Texts(List<(Worksheet Sheet, int Row, int Column)> cells, bool name)
    {
        var texts = new List<string?>(cells.Count);
        foreach (var (sheet, row, column) in cells)
        {
            var value = sheet[row, column];
            texts.Add(value.Kind switch
            {
                ValueKind.Empty => null,
                ValueKind.Text => value.Text,
                _ => sheet.Called(row, column),
            });
        }
        if (name)
            texts = [string.Join(" ", texts.Where(t => !string.IsNullOrEmpty(t)))];
        var cache = new XElement(C + "strCache", new XElement(C + "ptCount", new XAttribute("val", texts.Count)));
        for (var k = 0; k < texts.Count; k++)
        {
            if (texts[k] is { Length: > 0 } text)
                cache.Add(Point(k, text));
        }
        return cache;
    }

    static XElement Point(int index, string value) => new(C + "pt", new XAttribute("idx", index), new XElement(C + "v", value));

    /// <summary>
    /// The cells a chart's reference names, row by row and area by area, without those of hidden rows and columns
    /// where only visible cells are plotted; null for a reference that names no cells of the workbook.
    /// </summary>
    static List<(Worksheet Sheet, int Row, int Column)>? Referenced(Worksheet sheet, string formula, bool visibleOnly, int depth = 0)
    {
        var text = formula.Trim();
        if (text.StartsWith('='))
            text = text[1..].Trim();
        while (text.Length > 1 && text[0] == '(' && text[^1] == ')')
            text = text[1..^1].Trim();
        var cells = new List<(Worksheet, int, int)>();
        foreach (var area in Split(text))
        {
            var (prefix, address) = SheetOf(area);
            // [0] is the workbook itself, before a name of its own.
            var target = prefix is not (null or "[0]") ? sheet.Workbook.Sheet(prefix) : sheet;
            if (target is not { HasCells: true })
                return null;
            if (!RangeRef.TryParse(address, out var range))
            {
                // A defined name, of the sheet or of the workbook, that stands for cells.
                if (depth > 4 || Named(sheet.Workbook, prefix != null ? target : sheet, address) is not { } named
                    || Referenced(target, named, visibleOnly, depth + 1) is not { } found)
                    return null;
                cells.AddRange(found);
                continue;
            }
            // Whole columns and rows end where the sheet does; an empty cell of any other range is a point without a value, also behind the last.
            var used = target.UsedRange;
            var lastRow = range.LastRow < Grid.Rows - 1 ? range.LastRow : Math.Min(range.LastRow, used?.LastRow ?? -1);
            var lastColumn = range.LastColumn < Grid.Columns - 1 ? range.LastColumn : Math.Min(range.LastColumn, used?.LastColumn ?? -1);
            for (var row = range.Row; row <= lastRow && cells.Count < MostCells; row++)
            {
                // A row whose height was set to nothing is as hidden as one that says it.
                if (visibleOnly && target.Cells.Row(row) is { } stored && ((stored.Flags & RowFlags.Hidden) != 0 || (stored.Flags & RowFlags.CustomHeight) != 0 && stored.Height == 0))
                    continue;
                for (var column = range.Column; column <= lastColumn; column++)
                {
                    if (visibleOnly && target.ColumnPixels(column) == 0)
                        continue;
                    cells.Add((target, row, column));
                }
            }
        }
        return cells;
    }

    /// <summary>The areas of a union, split at the commas outside quoted sheet names.</summary>
    internal static List<string> Split(string text)
    {
        var areas = new List<string>();
        var (start, quoted) = (0, false);
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '\'')
                quoted = !quoted;
            else if (text[i] == ',' && !quoted)
            {
                areas.Add(text[start..i].Trim());
                start = i + 1;
            }
        }
        areas.Add(text[start..].Trim());
        return areas;
    }

    /// <summary>A reference's sheet name (null where it names none) and the rest: 'My sheet'!$A$1 or Data!B2:B9.</summary>
    internal static (string? Sheet, string Address) SheetOf(string area)
    {
        var mark = area.LastIndexOf('!');
        if (mark < 0)
            return (null, area);
        var name = area[..mark];
        if (name.Length > 1 && name[0] == '\'' && name[^1] == '\'')
            name = name[1..^1].Replace("''", "'", StringComparison.Ordinal);
        return (name, area[(mark + 1)..]);
    }

    /// <summary>What a defined name stands for, the sheet's own name before the workbook's.</summary>
    internal static string? Named(Workbook book, Worksheet sheet, string name)
    {
        string? found = null;
        foreach (var defined in book.Names)
        {
            if (!defined.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                continue;
            if (defined.Sheet == sheet)
                return defined.Text;
            if (defined.Sheet == null)
                found = defined.Text;
        }
        return found;
    }
}
