using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// Sparklines: small charts in cells.
public sealed partial class Worksheet
{
    /// <summary>The groups of the sheet's sparklines, the newest first as files list them.</summary>
    public IReadOnlyList<SparklineGroup> SparklineGroups => RangeSparklines.Read(this);

    /// <summary>The group a cell's sparkline is of; null for a cell without one.</summary>
    public SparklineGroup? SparklineGroup(int row, int column)
    {
        Check(row, column);
        return SparklineGroups.FirstOrDefault(g => g.Sparklines.Any(s => s.Cell.Row == row && s.Cell.Column == column));
    }

    /// <summary>
    /// Puts sparklines into cells of one row or column, as a new group, in place of any they had. Each draws a row of
    /// the data where there are as many rows as cells, else a column (measured).
    /// </summary>
    /// <param name="cells">The cells the sparklines are drawn in.</param>
    /// <param name="source">The cells of the values: A1:E3, Data!$A$1:$E$3 or a name for such cells.</param>
    /// <param name="look">What they are and look like; null for plain lines.</param>
    /// <exception cref="ArgumentException">The cells are of several rows and columns, the source names no cells, or it has neither as many rows nor as many columns.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public SparklineGroup AddSparklines(RangeRef cells, string source, SparklineLook? look = null)
    {
        ArgumentNullException.ThrowIfNull(source);
        Checked(cells);
        Unprotected();
        return RangeSparklines.Add(this, cells, source, look ?? new SparklineLook());
    }

    public SparklineGroup AddSparklines(string cells, string source, SparklineLook? look = null) => AddSparklines(RangeRef.Parse(cells), source, look);

    /// <summary>Puts sparklines of a type into cells, as Excel begins with them: a win and loss points out what is below zero.</summary>
    public SparklineGroup AddSparklines(string cells, string source, SparklineType type) =>
        AddSparklines(cells, source, new SparklineLook { Type = type, Negative = type == SparklineType.WinLoss });

    /// <summary>Gives the groups that have sparklines in a range another look.</summary>
    /// <exception cref="ArgumentException">The look's dates are no cells.</exception>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void SetSparklineLook(RangeRef range, SparklineLook look)
    {
        ArgumentNullException.ThrowIfNull(look);
        Checked(range);
        Unprotected();
        RangeSparklines.SetLook(this, range, look);
    }

    public void SetSparklineLook(string range, SparklineLook look) => SetSparklineLook(RangeRef.Parse(range), look);

    /// <summary>Gives a cell's sparkline other values to draw: cells of one row or column.</summary>
    /// <exception cref="ArgumentException">The source names no cells of one row or column.</exception>
    /// <exception cref="InvalidOperationException">The cell has no sparkline, or the sheet is protected.</exception>
    public void SetSparklineSource(CellRef cell, string source)
    {
        ArgumentNullException.ThrowIfNull(source);
        Check(cell.Row, cell.Column);
        Unprotected();
        RangeSparklines.SetSource(this, cell, source);
    }

    public void SetSparklineSource(string cell, string source) => SetSparklineSource(CellRef.Parse(cell), source);

    /// <summary>Draws a cell's sparkline in another cell, in place of one it had; it stays in its group and draws the same values.</summary>
    /// <exception cref="InvalidOperationException">The cell has no sparkline, or the sheet is protected.</exception>
    public void MoveSparkline(CellRef cell, CellRef destination)
    {
        Check(cell.Row, cell.Column);
        Check(destination.Row, destination.Column);
        Unprotected();
        RangeSparklines.Relocate(this, cell, destination);
    }

    public void MoveSparkline(string cell, string destination) => MoveSparkline(CellRef.Parse(cell), CellRef.Parse(destination));

    /// <summary>Makes the sparklines of a range one group, which looks like that of one of them: of the first in the range unless a cell is given.</summary>
    /// <exception cref="InvalidOperationException">The range, or the cell given, has no sparkline, or the sheet is protected.</exception>
    public void GroupSparklines(RangeRef range, CellRef? like = null)
    {
        Checked(range);
        Unprotected();
        RangeSparklines.Group(this, range, like);
    }

    public void GroupSparklines(string range, string? like = null) => GroupSparklines(RangeRef.Parse(range), like == null ? null : CellRef.Parse(like));

    /// <summary>Makes each sparkline of a range a group of its own; it looks as before.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void UngroupSparklines(RangeRef range)
    {
        Checked(range);
        Unprotected();
        RangeSparklines.Ungroup(this, range);
    }

    public void UngroupSparklines(string range) => UngroupSparklines(RangeRef.Parse(range));

    /// <summary>Takes the sparklines of a range away, or all those of the groups that have some there.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void RemoveSparklines(RangeRef range, bool groups = false)
    {
        Checked(range);
        Unprotected();
        RangeSparklines.Take(this, range, groups);
    }

    public void RemoveSparklines(string range, bool groups = false) => RemoveSparklines(RangeRef.Parse(range), groups);
}
