using FreeSlate.Xlsx.Checking;

namespace FreeSlate.Xlsx;

// What Excel's error checking finds in the sheet's cells and marks with a green corner.
public sealed partial class Worksheet
{
    (CellChecks Checks, (int, int, int, int) Key)? checks;
    List<(List<RangeRef> Ranges, ErrorCheck Checks)>? ignoring;

    /// <summary>The areas for which somebody ignores checks, read once.</summary>
    internal List<(List<RangeRef> Ranges, ErrorCheck Checks)> Ignoring
    {
        get => ignoring ??= Checking.IgnoredErrors.Read(this);
        set => ignoring = value;
    }

    /// <summary>What is known of the cells' faults, until something changes or is calculated.</summary>
    internal CellChecks Checks
    {
        get
        {
            Load();
            var key = (Workbook.Revision, Workbook.Parts.Writes, Workbook.Styles.Version, Workbook.Calculations);
            if (checks is not { } known || known.Key != key)
                checks = known = (new CellChecks(this), key);
            return known.Checks;
        }
    }

    /// <summary>Whether a window shows the green corners.</summary>
    internal bool ShowsErrors => Workbook.BackgroundChecking && !IsProtected;

    /// <summary>
    /// The checks a cell fails, whether they are on (<see cref="Workbook.ErrorChecks"/>) or not and ignored for the cell
    /// or not: Range.Errors(i).Value in Excel's object model. Values are those of the last calculation.
    /// </summary>
    public ErrorCheck ErrorChecks(int row, int column)
    {
        Check(row, column);
        return Checks.Failing(row, column, ErrorCheck.All);
    }

    /// <inheritdoc cref="ErrorChecks(int, int)"/>
    public ErrorCheck ErrorChecks(string cell)
    {
        var place = CellRef.Parse(cell);
        return ErrorChecks(place.Row, place.Column);
    }

    /// <summary>
    /// The checks a cell's green corner stands for: those it fails that are on and that nobody ignores for it. None on a
    /// protected sheet, where Excel shows no corners.
    /// </summary>
    public ErrorCheck ErrorMarks(int row, int column)
    {
        Check(row, column);
        return IsProtected ? ErrorCheck.None : Checks.Marks(row, column);
    }

    /// <inheritdoc cref="ErrorMarks(int, int)"/>
    public ErrorCheck ErrorMarks(string cell)
    {
        var place = CellRef.Parse(cell);
        return ErrorMarks(place.Row, place.Column);
    }

    /// <summary>The cells of a range that have a green corner, row by row, with what it stands for.</summary>
    public IEnumerable<(CellRef Cell, ErrorCheck Checks)> ErrorMarks(RangeRef range)
    {
        if (IsProtected || Checks.Area?.Intersect(range) is not { } area)
            yield break;
        for (var row = area.Row; row <= area.LastRow; row++)
        {
            foreach (var column in Checks.Places(row, area.Column, area.LastColumn))
            {
                if (Checks.Marks(row, column) is not ErrorCheck.None and var marks)
                    yield return (new CellRef(row, column), marks);
            }
        }
    }

    /// <summary>
    /// The next cell with a green corner behind a cell, row by row, where Excel's command "Error Checking" goes; without
    /// a cell the sheet's first. Null where there is none, and on a protected sheet, where the command cannot be chosen.
    /// </summary>
    /// <param name="back">Whether to go back: the last such cell before the given one, without one the sheet's last.</param>
    public CellRef? NextError(CellRef? from = null, bool back = false)
    {
        if (Checks.Area is not { } used)
            return null;
        if (!back)
        {
            foreach (var (cell, _) in ErrorMarks(used with { Row = Math.Max(used.Row, from?.Row ?? 0) }))
            {
                if (from is not { } after || cell.CompareTo(after) > 0)
                    return cell;
            }
            return null;
        }
        for (var row = Math.Min(used.LastRow, from?.Row ?? used.LastRow); row >= used.Row; row--)
        {
            CellRef? last = null;
            foreach (var (cell, _) in ErrorMarks(new RangeRef(row, used.Column, row, used.LastColumn)))
            {
                if (from is not { } before || cell.CompareTo(before) < 0)
                    last = cell;
            }
            if (last != null)
                return last;
        }
        return null;
    }

    /// <summary>The checks a user has told Excel to ignore for a cell (Range.Errors(i).Ignore).</summary>
    public ErrorCheck IgnoredErrors(int row, int column)
    {
        Check(row, column);
        return Checks.Ignored(row, column);
    }

    /// <inheritdoc cref="IgnoredErrors(int, int)"/>
    public ErrorCheck IgnoredErrors(string cell)
    {
        var place = CellRef.Parse(cell);
        return IgnoredErrors(place.Row, place.Column);
    }

    /// <summary>
    /// Has checks ignored for the cells of a range, whose corners are not green for them any more (the choice "Ignore
    /// Error" of the corner's menu), or, with false, no longer ignored: for all cells and all checks that is Excel's
    /// "Reset Ignored Errors". The file keeps with the sheet what is ignored; a new content of a cell ends it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void IgnoreErrors(RangeRef range, ErrorCheck checks, bool ignore = true)
    {
        Checked(range);
        Unprotected();
        checks &= ErrorCheck.All;
        if (checks != ErrorCheck.None)
            Checking.IgnoredErrors.Change(this, range, checks, ignore);
    }

    /// <inheritdoc cref="IgnoreErrors(RangeRef, ErrorCheck, bool)"/>
    public void IgnoreErrors(string range, ErrorCheck checks, bool ignore = true) => IgnoreErrors(RangeRef.Parse(range), checks, ignore);
}
