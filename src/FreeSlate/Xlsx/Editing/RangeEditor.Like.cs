using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

static partial class RangeEditor
{
    /// <summary>
    /// Gives cells of one column, from the top down, the look of another cell as Flash Fill does: all of it where that has neither fill nor borders;
    /// where it has a fill the cells keep the one they had, or none, and so with borders (measured: beside a yellow cell with bold letters the others
    /// are bold and not yellow, a green one beside it stays green, but loses its fill beside a cell without one).
    /// </summary>
    internal static void LookLike(Worksheet sheet, IReadOnlyList<CellRef> cells, CellRef like)
    {
        var styles = sheet.Workbook.Styles;
        var style = sheet.StyleIndex(like.Row, like.Column);
        var look = styles.CellFormat(style);
        var (filled, framed) = (look.Fill.Pattern != FillPattern.None, look.Border != new Styles.CellBorder());
        var made = new Dictionary<int, int>();
        var changed = false;
        foreach (var cell in cells)
        {
            var old = sheet.StyleIndex(cell.Row, cell.Column);
            if (!made.TryGetValue(old, out var index))
            {
                index = style;
                if (filled)
                    index = styles.EnsureChanged(index, new FormatChange { Fill = styles.CellFormat(old).Fill });
                if (framed)
                    index = styles.EnsureBorders(index, styles.CellFormat(old).Border);
                made[old] = index;
            }
            if (index == old)
                continue;
            sheet.Cells.Ensure(cell.Row, cell.Column).Style = index;
            changed = true;
        }
        if (!changed)
            return;
        sheet.Refit(cells[0].Row, cells[^1].Row);
        Relined(sheet, cells[0].Row, cells[^1].Row);
    }
}
