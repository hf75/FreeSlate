using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

static partial class CellEditor
{
    /// <summary>
    /// Lines put in take the formats of the line before them, as Excel's Insert gives them by default (from the left or
    /// above), or of the one behind them where that is asked for: the formats of its cells, and of a row its format and
    /// height, of a column its width and format. But the lines around a cell they have only as far as the cells on both
    /// sides have the same (see <see cref="Between"/>). They are in the outline where that line is, but never hidden (measured
    /// with groups that show and folded ones, with both ways to put lines in). Cells that become check boxes this way hold FALSE, as those Excel makes
    /// by its command (measured, also for the rows and columns of a table).
    /// </summary>
    /// <returns>The format whole columns put in are to have, which the markup beside the cells gives them; null where that is none of them.</returns>
    internal static int? Formats(LineEdit edit)
    {
        var like = edit.Behind ? edit.At + edit.Count : edit.Plain ? -1 : edit.At - 1;
        if (!edit.Insert || like < 0 || like > edit.Max)
            return null;
        // The line on the other side; at the edge of the sheet there is none, where a row put in has no lines, a column all of them (measured).
        var other = edit.Behind ? edit.At - 1 : edit.At + edit.Count;
        var alone = other < 0 && !edit.Rows;
        if (other > edit.Max)
            other = -1;
        var (sheet, cells, styles) = (edit.Sheet, edit.Sheet.Cells, edit.Sheet.Workbook.Styles);
        var made = new Dictionary<(int, int), int>();
        if (edit.Rows)
        {
            var (source, beyond) = (cells.Row(like), other < 0 ? null : cells.Row(other));
            for (var r = edit.At; r < Math.Min(Grid.Rows, edit.At + edit.Count) && (source != null || beyond != null); r++)
            {
                if (edit.Whole && source is { HasProperties: true })
                {
                    var row = cells.EnsureRow(r);
                    (row.Style, row.Height, row.Descent, row.OutlineLevel) = (source.Style, source.Height, source.Descent, source.OutlineLevel);
                    row.Flags = source.Flags & (RowFlags.CustomFormat | RowFlags.CustomHeight);
                    if ((row.Flags & RowFlags.CustomFormat) != 0)
                        row.Style = Of(source.Style, beyond != null && (beyond.Flags & RowFlags.CustomFormat) != 0 ? beyond.Style : 0);
                }
                // The cells of either side, by their columns.
                for (var (i, k) = (0, 0); i < (source?.Count ?? 0) || k < (beyond?.Count ?? 0);)
                {
                    int column = Math.Min(i < (source?.Count ?? 0) ? source!.Cells[i].Column : Grid.Columns, k < (beyond?.Count ?? 0) ? beyond!.Cells[k].Column : Grid.Columns);
                    var (one, two) = (i < (source?.Count ?? 0) && source!.Cells[i].Column == column ? i++ : -1, k < (beyond?.Count ?? 0) && beyond!.Cells[k].Column == column ? k++ : -1);
                    if (column < edit.BandFirst || column > edit.BandLast)
                        continue;
                    var had = one < 0 ? sheet.Inherited(like, column) : source!.Cells[one].Style;
                    var style = Of(had, two >= 0 ? beyond!.Cells[two].Style : other < 0 ? 0 : sheet.Inherited(other, column));
                    if (one >= 0 && had != 0 && style != 0 || style != sheet.Inherited(r, column))
                        Take(ref cells.Ensure(r, column), style, styles);
                }
            }
            return null;
        }

        // The columns are still listed as they were before the edit, but those of the sheet's own cells have moved.
        int Listed(int column) => column < 0 ? 0 : sheet.ColumnStyle(edit.Whole && column >= edit.At ? column - edit.Count : column);
        var whole = edit.Whole ? Of(Listed(like), Listed(other)) : 0;
        for (var r = edit.BandFirst; r <= Math.Min(edit.BandLast, cells.RowCount - 1); r++)
        {
            if (cells.Row(r) is not { } row)
                continue;
            var (one, two) = (row.Find(like), other < 0 ? -1 : row.Find(other));
            if (one < 0 && two < 0)
                continue;
            var own = (row.Flags & RowFlags.CustomFormat) != 0;
            var had = one >= 0 ? row.Cells[one].Style : own ? row.Style : Listed(like);
            var style = Of(had, two >= 0 ? row.Cells[two].Style : own ? row.Style : Listed(other));
            for (var c = edit.At; c < Math.Min(Grid.Columns, edit.At + edit.Count); c++)
            {
                if (one >= 0 && had != 0 && style != 0 || style != (own ? row.Style : edit.Whole ? whole : sheet.ColumnStyle(c)))
                    Take(ref cells.Edit(r)!.Ensure(c), style, styles);
            }
        }
        return edit.Whole ? whole : null;

        int Of(int style, int beyond)
        {
            if (style == beyond || alone)
                return style;
            if (!made.TryGetValue((style, beyond), out var found))
                made[(style, beyond)] = found = Between(style, beyond, styles);
            return found;
        }
    }

    /// <summary>
    /// A format for cells put in between two others: that of the first, with a line on a side only where both have the same there,
    /// in style, weight and color; the diagonals count together (measured with 32 pairs, for rows, columns and cells shifted,
    /// with the formats of either side, for whole lines and in tables).
    /// </summary>
    static int Between(int style, int other, Stylesheet styles)
    {
        var (border, beyond) = (styles.CellFormat(style).Border, styles.CellFormat(other).Border);
        var diagonals = border.Diagonal == beyond.Diagonal && border.DiagonalUp == beyond.DiagonalUp && border.DiagonalDown == beyond.DiagonalDown;
        var kept = border with
        {
            Left = border.Left == beyond.Left ? border.Left : default,
            Right = border.Right == beyond.Right ? border.Right : default,
            Top = border.Top == beyond.Top ? border.Top : default,
            Bottom = border.Bottom == beyond.Bottom ? border.Bottom : default,
            Diagonal = diagonals ? border.Diagonal : default,
            DiagonalUp = diagonals && border.DiagonalUp,
            DiagonalDown = diagonals && border.DiagonalDown,
        };
        return kept == border ? style : styles.EnsureBorders(style, kept);
    }

    /// <summary>Gives columns put in their format where it is not the one the column beside them has.</summary>
    static void ColumnFormats(LineEdit edit, int? format)
    {
        if (format is not { } style || Enumerable.Range(edit.At, Math.Min(edit.Count, Grid.Columns - edit.At)).All(c => edit.Sheet.ColumnStyle(c) == style))
            return;
        var list = ColumnList.Read(edit.Sheet);
        list.Change(edit.At, Math.Min(edit.At + edit.Count, Grid.Columns) - 1, look => look with { Style = style });
        list.Write();
        edit.Sheet.MarkupChanged();
    }
}
