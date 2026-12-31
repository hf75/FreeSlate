using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Charts;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The values the newer kinds of charts (cx:chartSpace: waterfall, funnel, treemap …) take from their cells, for drawing. Their
/// parts name the cells alone, by hidden names of the workbook, and keep no values once Excel saved them, so that a chart
/// drawn from its part would show nothing.
/// </summary>
static class ExtendedValues
{
    static readonly XNamespace Cx = ExtendedXml.Cx;

    /// <summary>Gives the data of a chart part the values of the cells of the workbook they name.</summary>
    /// <param name="sheet">The sheet the chart lies on, whose names a reference may use.</param>
    public static void Fill(XDocument chart, Worksheet sheet)
    {
        if (chart.Root is not { } root || root.Name.Namespace != Cx)
            return;
        ChartCaches.Renew(chart, sheet);
        // The renderer takes formats of numbers in the notation of files, which these are not in (see ExtendedXml.FormatOf).
        foreach (var format in root.Descendants(Cx + "numFmt"))
        {
            if (ExtendedXml.FormatOf(format, sheet.Workbook.Culture) is { } code)
                format.SetAttributeValue("formatCode", code);
        }
        Points(root, sheet);
    }

    /// <summary>Writes the values of the cells into the data of a chart, as a chart outside of a workbook keeps them.</summary>
    internal static void Points(XElement root, Worksheet sheet)
    {
        foreach (var dimension in root.Descendants(Cx + "data").Elements().Where(e => e.Name.LocalName is "strDim" or "numDim").ToList())
        {
            if (dimension.Element(Cx + "f") is not { } formula || ExtendedNames.Resolve(sheet.Workbook, formula.Value) is not { } reference || ChartCells.Of(sheet, reference) is not { } cells)
                continue;
            var levels = Levels(dimension.Name.LocalName == "numDim", cells, (string?)formula.Attribute("dir") != "row", sheet.Workbook);
            dimension.Elements(Cx + "lvl").Remove();
            formula.AddAfterSelf(levels);
        }
    }

    /// <summary>The levels of a dimension: numbers with the format of their first cell, or the lines of names, the innermost first.</summary>
    static List<XElement> Levels(bool numbers, ChartCells cells, bool down, Workbook book)
    {
        if (numbers)
        {
            var read = cells.Read(true);
            return [new XElement(Cx + "lvl", new XAttribute("ptCount", read.Count), new XAttribute("formatCode", read.FirstFormat), read.Filled.Where(h => !(h.Value.Kind == ValueKind.Error && h.Value.Error == CellError.NotAvailable))
                .Select(h => Point(h.Index, ChartCaches.Number(h.Value.Kind switch { ValueKind.Number => h.Value.Number, ValueKind.Logical when h.Value.Logical => 1, _ => 0 }))))];
        }
        var made = new List<XElement>();
        for (var line = Math.Min(cells.Lines(down), 1 << 8) - 1; line >= 0; line--)
        {
            if (cells.Hides(down, line))
                continue;
            var read = cells.Read(true, down, line);
            made.Add(new XElement(Cx + "lvl", new XAttribute("ptCount", read.Count), read.Filled.Select(h => (h.Index, Text: ChartCells.Text(h, book))).Where(t => t.Text.Length > 0).Select(t => Point(t.Index, t.Text))));
        }
        return made;
    }

    static XElement Point(int index, string value) => new(Cx + "pt", new XAttribute("idx", index), value);
}
