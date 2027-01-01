using System.Xml.Linq;

namespace FreeSlate.Pptx;

public sealed partial class TableRenderer
{
    /// <summary>
    /// How large a table is drawn, in points: its columns, its rows as the texts of their own cells make them, and the rows with the texts of merged cells, too: these make the last of their rows higher (measured:
    /// four lines of 18 points over two rows of 40 points make the second one 53.6 high, 40 beneath it staying), which PowerPoint writes into the file when a table changes.
    /// </summary>
    internal (double[] Columns, double[] Own, double[] Rows)? Sizes(XElement table)
    {
        var tblPr = table.Element(Ns.A + "tblPr");
        var columns = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Select(c => (c.Long("w") ?? 0) / Units.EmuPerPoint).ToArray() ?? [];
        var rows = table.Elements(Ns.A + "tr").ToList();
        if (columns.Length == 0 || rows.Count == 0)
            return null;
        var cells = CellsOf(rows, columns.Length);
        var (heights, layouts) = Heights(rows, columns, cells, Style(tblPr), tblPr);
        var own = rows.Select(r => (r.Long("h") ?? 0) / Units.EmuPerPoint).ToArray();
        foreach (var cell in cells.Where(c => c.RowSpan == 1))
        {
            var (_, _, top, bottom) = Margins(cell.Element);
            own[cell.Row] = Math.Max(own[cell.Row], (Turned(cell) == null ? layouts[cell].Bound : 2) + top + bottom);
        }
        return (columns, own, heights);
    }
}
