using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// What the menu of a filter's button shows: the values of a column of the sheet's AutoFilter to choose from, the colors and icons that
    /// occur, the commands it offers. The rows that filters of other columns hide are left out; those hidden by hand are not, as the filter shows them
    /// again. <see cref="FilterChoices.Keep"/> makes the filter of the lines chosen.
    /// </summary>
    /// <param name="field">The column's number in the filter, from 1.</param>
    /// <exception cref="InvalidOperationException">The sheet has no AutoFilter.</exception>
    /// <exception cref="ArgumentOutOfRangeException">The filter has no such column.</exception>
    public FilterChoices FilterChoices(int field) => AutoFilterRange is { } area
        ? FilterColumns.Menu(this, area, Filtering.Markup(this), field) : throw new InvalidOperationException($"{Name} has no AutoFilter.");
}

public sealed partial class Table
{
    /// <summary>What the menu of the button in a column's header shows (see <see cref="Worksheet.FilterChoices(int)"/>).</summary>
    /// <param name="field">The column's number in the table, from 1.</param>
    /// <exception cref="InvalidOperationException">The table's filter is turned off.</exception>
    /// <exception cref="ArgumentOutOfRangeException">The table has no such column.</exception>
    public FilterChoices FilterChoices(int field) => AutoFilterRange is { } area
        ? FilterColumns.Menu(Sheet, area, Filtering.Markup(Current), field) : throw new InvalidOperationException($"The filter of {Name} is turned off.");

    /// <summary>What the menu of a column shows, by the column's name.</summary>
    public FilterChoices FilterChoices(string column) => FilterChoices(Known(column) + 1);
}
