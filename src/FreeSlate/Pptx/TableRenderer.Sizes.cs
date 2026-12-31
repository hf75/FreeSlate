using System.Xml.Linq;

namespace FreeSlate.Pptx;

public sealed partial class TableRenderer
{
    /// <summary>
    /// How large a table is drawn, in points: its columns, its rows as their texts make them, and how high the rows have to be for the texts of merged cells, too: these make the last of their rows higher in
    /// PowerPoint (measured: four lines of 18 points over two rows of 40 points make the second one 53.6 high, 40 beneath it staying). The drawing does not do this by itself, so the changes to tables write it out.
    /// </summary>
    internal (double[] Columns, double[] Rows, double[] Needed)? Sizes(XElement table)
    {
        var tblPr = table.Element(Ns.A + "tblPr");
        var columns = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Select(c => (c.Long("w") ?? 0) / Units.EmuPerPoint).ToArray() ?? [];
        var rows = table.Elements(Ns.A + "tr").ToList();
        if (columns.Length == 0 || rows.Count == 0)
            return null;
        var cells = CellsOf(rows, columns.Length);
        var (heights, layouts) = Heights(rows, columns, cells, Style(tblPr), tblPr);
        var needed = heights.ToArray();
        foreach (var cell in cells.Where(c => c.RowSpan > 1 && Turned(c) == null).OrderBy(c => c.Row + c.RowSpan))
        {
            var end = Math.Min(rows.Count, cell.Row + cell.RowSpan);
            var (_, _, top, bottom) = Margins(cell.Element);
            var missing = layouts[cell].Bound + top + bottom - Enumerable.Range(cell.Row, end - cell.Row).Sum(r => needed[r]);
            if (missing > 0)
                needed[end - 1] += missing;
        }
        return (columns, heights, needed);
    }
}
