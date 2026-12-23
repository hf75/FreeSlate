namespace FreeSlate.Xlsx;

// How far rows and columns reach, in pixels of a screen of 96 dots per inch.
public sealed partial class Worksheet
{
    /// <summary>The height of the rows from one up to, not with, another: a negative number where the other comes first. Hidden rows have none.</summary>
    internal long RowsHeight(int from, int to)
    {
        if (to < from)
            return -RowsHeight(to, from);
        Fitting? fitting = null;
        var height = 0L;
        for (var r = from; r < to; r++)
        {
            if (r >= Cells.RowCount)
                return height + (long)(to - r) * (fitting ??= new Fitting(this)).Unlisted;
            if (Cells.Row(r) is not { } row)
                height += (fitting ??= new Fitting(this)).Unlisted;
            else if ((row.Flags & Xlsx.Cells.RowFlags.Hidden) == 0)
                height += double.IsNaN(row.Height) ? (fitting ??= new Fitting(this)).Row(r) : (int)Math.Round(row.Height * 4 / 3, MidpointRounding.AwayFromZero);
        }
        return height;
    }

    /// <summary>The width of the columns from one up to, not with, another.</summary>
    internal long ColumnsWidth(int from, int to)
    {
        if (to < from)
            return -ColumnsWidth(to, from);
        var width = 0L;
        for (var c = from; c < to; c++)
            width += ColumnPixels(c);
        return width;
    }

    /// <summary>Whether no cell of a range holds a value or a formula.</summary>
    internal bool IsBlank(RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (this[r, c].Kind != ValueKind.Empty || HasFormula(r, c))
                    return false;
            }
        }
        return true;
    }
}
