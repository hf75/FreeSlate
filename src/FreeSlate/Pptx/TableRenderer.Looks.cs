using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Pptx;

/// <summary>What a cell of a table is drawn with: its place in the grid, filling, distances in points, borders and text.</summary>
sealed record CellLook(XElement Element, int Row, int Column, int RowSpan, int ColumnSpan, Fill Fill, (double Left, double Right, double Top, double Bottom) Room,
    Outline? Left, Outline? Right, Outline? Top, Outline? Bottom, Outline? Falling, Outline? Rising, TextRenderer.Looks Text);

/// <summary>What a table is drawn with; its columns' widths and rows' heights in points, the rows as high as their text makes them.</summary>
sealed record TableLook(double[] Columns, double[] Rows, List<CellLook> Cells, Fill Ground, string? Style, XElement? Properties);

public sealed partial class TableRenderer
{
    /// <summary>A table with all its cells say after its style.</summary>
    internal TableLook? Look(XElement table)
    {
        var tblPr = table.Element(Ns.A + "tblPr");
        var columns = table.Element(Ns.A + "tblGrid")?.Elements(Ns.A + "gridCol").Select(c => (c.Long("w") ?? 0) / Units.EmuPerPoint).ToArray() ?? [];
        var rows = table.Elements(Ns.A + "tr").ToList();
        if (columns.Length == 0 || rows.Count == 0)
            return null;
        var style = Style(tblPr);
        var cells = CellsOf(rows, columns.Length);
        var (heights, _) = Heights(rows, columns, cells, style, tblPr);
        var covers = new Cell?[rows.Count, columns.Length];
        var parts = new Dictionary<Cell, List<XElement>>();
        foreach (var cell in cells)
        {
            parts[cell] = PartsOf(cell, rows.Count, columns.Length, tblPr, style);
            for (var r = cell.Row; r < Math.Min(rows.Count, cell.Row + cell.RowSpan); r++)
            {
                for (var c = cell.Column; c < Math.Min(columns.Length, cell.Column + cell.ColumnSpan); c++)
                    covers[r, c] = cell;
            }
        }
        var (verticals, horizontals) = Borders(covers, cell => parts[cell]);
        var looks = new List<CellLook>();
        foreach (var cell in cells)
        {
            var (l, r, t, b) = Margins(cell.Element);
            var (right, bottom) = (Math.Min(columns.Length, cell.Column + cell.ColumnSpan), Math.Min(rows.Count, cell.Row + cell.RowSpan));
            looks.Add(new CellLook(cell.Element, cell.Row, cell.Column, bottom - cell.Row, right - cell.Column, CellFill(cell.Element.Element(Ns.A + "tcPr"), parts[cell]), (l, r, t, b),
                verticals[cell.Row, cell.Column], verticals[cell.Row, right], horizontals[cell.Row, cell.Column], horizontals[bottom, cell.Column],
                Own(cell, "lnTlToBr") ?? Border(parts[cell], _ => "tl2br").Outline, Own(cell, "lnBlToTr") ?? Border(parts[cell], _ => "tr2bl").Outline,
                text.LooksOfCell(cell.Element.Element(Ns.A + "txBody") ?? new XElement(Ns.A + "txBody"), TextStyles(style, Parts(cell, rows.Count, columns.Length, tblPr)))));
        }
        return new TableLook(columns, heights, looks, TableBackground(tblPr, style), tblPr?.Element(Ns.A + "tableStyleId")?.Value, tblPr);
    }
}
