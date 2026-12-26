using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The charts that show a pivot table without a sheet. They name it in an extension (c15:pivotSource) and hold its values
/// themselves, as literals: a series for each column but the totals, its categories the rows but the totals (measured:
/// a chart Excel makes on the data model). When the table is laid out anew they take its new values.
/// </summary>
static class SheetlessCharts
{
    static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    static readonly XNamespace C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";

    /// <summary>The charts of a table without a sheet: those that name it, the workbook's name in brackets before its own.</summary>
    public static IEnumerable<Chart> Of(PivotTable table) =>
        from sheet in table.Workbook.Sheets
        from chart in sheet.Charts
        where TableName(chart) is { } name && name.Equals(table.Name, StringComparison.OrdinalIgnoreCase)
        select chart;

    static string? TableName(Chart chart) => TableName(chart.Root);

    static string? TableName(XElement chart) =>
        chart.Element(C + "extLst")?.Descendants(C15 + "pivotSource").FirstOrDefault()?.Element(C15 + "name")?.Value is { } name ? name[(name.LastIndexOf(']') + 1)..] : null;

    /// <summary>The table a chart shows: one without a sheet, or one the chart names with its sheet, "[Book1.xlsx]Sheet2!PivotTable1"; null for a chart of cells.</summary>
    public static PivotTable? TableOf(Chart chart) => TableOf(chart.Root, chart.Sheet.Workbook);

    public static PivotTable? TableOf(XElement chart, Workbook book)
    {
        if (TableName(chart) is { } behind)
            return book.SheetlessPivotTables.FirstOrDefault(t => t.Name.Equals(behind, StringComparison.OrdinalIgnoreCase));
        if (chart.Element(C + "pivotSource")?.Element(C + "name")?.Value is not { } name || name.LastIndexOf('!') is not (>= 0 and var bang))
            return null;
        var sheet = name[..bang].Trim('\'').Replace("''", "'", StringComparison.Ordinal);
        return book.Sheet(sheet[(sheet.IndexOf(']') + 1)..])?.PivotTable(name[(bang + 1)..]);
    }

    /// <summary>Takes tables without a sheet away whose last chart is gone.</summary>
    public static void Sweep(Workbook book)
    {
        foreach (var table in book.SheetlessPivotTables)
        {
            if (!Of(table).Any())
                Take(table);
        }
    }

    /// <summary>Takes a table without a sheet away, and its cache where nothing else shows that.</summary>
    public static void Take(PivotTable table)
    {
        var (book, cache) = (table.Workbook, table.CacheOrNull);
        if (book.Package.Relationships(book.PartName).FirstOrDefault(r => !r.External && string.Equals(r.Target, table.Part, StringComparison.OrdinalIgnoreCase)) is not { } relationship)
            return;
        SlicerSync.Gone(table);
        SheetParts.Remove(book.Package, book.PartName, relationship);
        book.ChangeExtensions(e => SlicerParts.Unlist(e, relationship.Id));
        book.ForgetPivot(table.Part);
        if (cache != null && SlicerSync.Keeps(cache))
            book.ListPivotCache(cache);
        else if (cache != null && cache.PivotTables.Count == 0)
            PivotMaker.Take(cache);
    }

    /// <summary>Gives the charts of a table its series, categories and values.</summary>
    public static void Follow(PivotTable table)
    {
        foreach (var chart in Of(table).ToList())
        {
            var (names, categories, _, values, formats, _, _) = PivotLayout.Plotted(table);
            if (chart.Plot.Elements().Where(e => ChartXml.Groups.Contains(e.Name.LocalName)).ToList() is not [var group])
                continue;
            var kind = chart.KindOf(group);
            chart.Change(() =>
            {
                // The series there are keep their looks; further ones look as a new chart has them, or as the chart's style does where the others say nothing of their own.
                var series = group.Elements(C + "ser").ToList();
                var own = series.Count > 0 ? series[0].Element(C + "spPr") != null : chart.Root.Descendants(C + "txPr").Any();
                for (var i = names.Count; i < series.Count; i++)
                    series[i].Remove();
                for (var i = 0; i < names.Count; i++)
                {
                    if (i >= series.Count)
                    {
                        var added = own || i == 0 ? chart.Made(ChartMarkup.Series(kind, new SeriesSource("$A$1", "$A$1", "$A$1"), i, categories.Count)) : new XElement(series[0]);
                        if (!own)
                            added.Elements().Where(e => e.Name == C + "spPr" || e.Name == C + "extLst" || e.Name == C + "dPt").Remove();
                        added.Element(C + "idx")?.SetAttributeValue("val", i);
                        added.Element(C + "order")?.SetAttributeValue("val", i);
                        if (i > 0)
                            series[i - 1].AddAfterSelf(added);
                        else
                            ChartXml.Put(group, added, ChartXml.Group);
                        series.Add(added);
                    }
                    Fill(series[i], names[i], categories, values[i], formats[i]);
                }
            });
        }
    }

    static void Fill(XElement series, string name, List<string> categories, CellValue[] values, string format)
    {
        Put("tx", new XElement(C + "v", name));
        Put("cat", new XElement(C + "strLit", Points(categories.Count, categories.Select((text, i) => (i, text)))));
        Put("val", new XElement(C + "numLit", new XElement(C + "formatCode", format), Points(values.Length,
            values.Select((v, i) => (i, v)).Where(p => p.v.IsNumber).Select(p => (p.i, p.v.Number.ToString("R", CultureInfo.InvariantCulture))))));

        void Put(string element, XElement content)
        {
            if (series.Element(C + element) is { } there)
                there.ReplaceNodes(content);
            else
                ChartXml.Put(series, new XElement(C + element, content), ChartXml.Series);
        }
    }

    static IEnumerable<XElement> Points(int count, IEnumerable<(int Index, string Text)> points)
    {
        yield return new XElement(C + "ptCount", new XAttribute("val", count));
        foreach (var (index, text) in points)
            yield return new XElement(C + "pt", new XAttribute("idx", index), new XElement(C + "v", text));
    }
}
