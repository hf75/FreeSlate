using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// Levels of the outline given directly, whether a group is open, and outlines made of formulas.
public sealed partial class Worksheet
{
    /// <summary>Gives rows their place in the outline: 0 for no group, up to 7.</summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such level.</exception>
    public void SetRowOutlineLevel(int first, int last, int level)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(level);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(level, 7);
        Lines(first, last, Grid.Rows);
        Unprotected();
        ChangeRows(first, level > 0 ? last : Math.Min(last, Cells.RowCount - 1), row => row.OutlineLevel = (byte)level);
        SheetSections.OutlineDepth(this, rows: true);
    }

    /// <summary>Gives columns their place in the outline: 0 for no group, up to 7.</summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such level.</exception>
    public void SetColumnOutlineLevel(int first, int last, int level)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(level);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(level, 7);
        Lines(first, last, Grid.Columns);
        Unprotected();
        var list = ColumnList.Read(this);
        list.Change(first, last, look => look with { Level = level });
        list.Write();
        SheetSections.OutlineDepth(this, rows: false);
    }

    /// <summary>Whether a row stands for a group: the rows above it (below it where <see cref="SummaryBelow"/> is off) lie deeper in the outline.</summary>
    public bool IsSummaryRow(int row)
    {
        Check(row, 0);
        return Group(RowLevels(), row, SummaryBelow).Count > 0;
    }

    /// <summary>Whether a column stands for a group (see <see cref="IsSummaryRow"/>).</summary>
    public bool IsSummaryColumn(int column)
    {
        Check(0, column);
        return Group(ColumnLevels(ColumnList.Read(this)), column, SummaryRight).Count > 0;
    }

    /// <summary>
    /// Makes an outline of the sheet's formulas, as Excel's AutoOutline does: the rows (and columns) a formula sums up beside it become a group, with those between them and the formula, and
    /// groups summed up again lie deeper. <see cref="SummaryBelow"/> and <see cref="SummaryRight"/> follow from where the first totals stand. The outline there was goes.
    /// </summary>
    /// <param name="range">The cells whose formulas count; null for all, and for the outline of the whole sheet.</param>
    /// <exception cref="InvalidOperationException">No formula sums up rows or columns beside it, or the sheet is protected.</exception>
    public void AutoOutline(RangeRef? range = null)
    {
        Unprotected();
        Load();
        var (rows, columns) = OutlineMaker.Read(this, range);
        if (rows.Groups.Count == 0 && columns.Groups.Count == 0)
            throw new InvalidOperationException("Cannot create an outline.");
        ClearOutline(range ?? new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1));
        if (rows.Groups.Count > 0)
        {
            SummaryBelow = rows.After;
            foreach (var (first, last, level) in OutlineMaker.Levels(rows.Groups))
                SetRowOutlineLevel(first, last, level);
        }
        if (columns.Groups.Count > 0)
        {
            SummaryRight = columns.After;
            foreach (var (first, last, level) in OutlineMaker.Levels(columns.Groups))
                SetColumnOutlineLevel(first, last, level);
        }
    }

    /// <summary>Whether the group a row stands for is open (see <see cref="SetRowDetails"/>); true for a row that stands for none.</summary>
    public bool RowDetailsShown(int row)
    {
        Check(row, 0);
        return Group(RowLevels(), row, SummaryBelow) is not { Count: > 0 } group || group.Exists(r => !RowHidden(r));
    }

    /// <summary>Whether the group a column stands for is open (see <see cref="SetColumnDetails"/>); true for a column that stands for none.</summary>
    public bool ColumnDetailsShown(int column)
    {
        Check(0, column);
        return Group(ColumnLevels(ColumnList.Read(this)), column, SummaryRight) is not { Count: > 0 } group || group.Exists(c => !ColumnHidden(c));
    }
}
