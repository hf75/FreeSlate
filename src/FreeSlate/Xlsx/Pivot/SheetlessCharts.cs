using System.Globalization;
using System.Xml.Linq;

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
        let name = chart.Root.Element(C + "extLst")?.Descendants(C15 + "pivotSource").FirstOrDefault()?.Element(C15 + "name")?.Value
        where name != null && name[(name.LastIndexOf(']') + 1)..].Equals(table.Name, StringComparison.OrdinalIgnoreCase)
        select chart;

    /// <summary>Gives the charts of a table its series, categories and values.</summary>
    public static void Follow(PivotTable table)
    {
        foreach (var chart in Of(table).ToList())
        {
            var (names, categories, values, formats) = PivotLayout.Plotted(table);
            if (chart.Root.Descendants(C + "ser").Select(s => s.Parent!).Distinct().ToList() is not [var group])
                continue;
            chart.Change(() =>
            {
                // The series there are keep their looks; further ones look as the chart's style has them.
                var series = group.Elements(C + "ser").ToList();
                for (var i = names.Count; i < series.Count; i++)
                    series[i].Remove();
                for (var i = 0; i < names.Count; i++)
                {
                    if (i >= series.Count)
                    {
                        var added = new XElement(series[0]);
                        added.Elements().Where(e => e.Name == C + "spPr" || e.Name == C + "extLst" || e.Name == C + "dPt").Remove();
                        added.Element(C + "idx")?.SetAttributeValue("val", i);
                        added.Element(C + "order")?.SetAttributeValue("val", i);
                        series[i - 1].AddAfterSelf(added);
                        series.Add(added);
                    }
                    Fill(series[i], names[i], categories, values[i], formats[i]);
                }
            });
        }
    }

    static void Fill(XElement series, string name, List<string> categories, CellValue[] values, string format)
    {
        Put("tx", new XElement(C + "v", name), "order");
        Put("cat", new XElement(C + "strLit", Points(categories.Count, categories.Select((text, i) => (i, text)))), "tx");
        Put("val", new XElement(C + "numLit", new XElement(C + "formatCode", format), Points(values.Length,
            values.Select((v, i) => (i, v)).Where(p => p.v.IsNumber).Select(p => (p.i, p.v.Number.ToString("R", CultureInfo.InvariantCulture))))), "cat");

        void Put(string element, XElement content, string behind)
        {
            if (series.Element(C + element) is { } there)
                there.ReplaceNodes(content);
            else
                series.Element(C + behind)?.AddAfterSelf(new XElement(C + element, content));
        }
    }

    static IEnumerable<XElement> Points(int count, IEnumerable<(int Index, string Text)> points)
    {
        yield return new XElement(C + "ptCount", new XAttribute("val", count));
        foreach (var (index, text) in points)
            yield return new XElement(C + "pt", new XAttribute("idx", index), new XElement(C + "v", text));
    }
}
