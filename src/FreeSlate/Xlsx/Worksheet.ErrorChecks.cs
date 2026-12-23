using FreeSlate.Xlsx.Checking;

namespace FreeSlate.Xlsx;

// What Excel's error checking finds in the sheet's cells and marks with a green corner.
public sealed partial class Worksheet
{
    /// <summary>The checks a user has told Excel to ignore for a cell.</summary>
    public ErrorCheck IgnoredErrors(int row, int column)
    {
        Check(row, column);
        return Checking.IgnoredErrors.At(Checking.IgnoredErrors.Read(this), row, column);
    }

    /// <inheritdoc cref="IgnoredErrors(int, int)"/>
    public ErrorCheck IgnoredErrors(string cell)
    {
        var place = CellRef.Parse(cell);
        return IgnoredErrors(place.Row, place.Column);
    }

    /// <summary>
    /// Has checks ignored for the cells of a range, whose corners are not green for them any more (the choice "Ignore
    /// Error" of the corner's menu), or, with false, no longer ignored. The file keeps it with the sheet.
    /// </summary>
    public void IgnoreErrors(RangeRef range, ErrorCheck checks, bool ignore = true)
    {
        Checked(range);
        checks &= ErrorCheck.All;
        if (checks != ErrorCheck.None)
            Checking.IgnoredErrors.Change(this, range, checks, ignore);
    }

    /// <inheritdoc cref="IgnoreErrors(RangeRef, ErrorCheck, bool)"/>
    public void IgnoreErrors(string range, ErrorCheck checks, bool ignore = true) => IgnoreErrors(RangeRef.Parse(range), checks, ignore);
}
