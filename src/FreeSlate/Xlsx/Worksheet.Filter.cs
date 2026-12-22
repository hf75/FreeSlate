using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

// The sheet's AutoFilter, as Excel's Range.AutoFilter keeps it.
public sealed partial class Worksheet
{
    /// <summary>The range of the sheet's AutoFilter, its headers and all; null where the sheet has none.</summary>
    public RangeRef? AutoFilterRange => Filtering.Range(this);

    /// <summary>
    /// Turns the sheet's AutoFilter on over a range whose first row holds the headers, as Excel's Range.AutoFilter
    /// without criteria does where the sheet has none; a filter that is on stays as it is. A single cell or a single row
    /// takes the block of cells around it, up to the empty rows and columns (Excel's current region; measured: A1 and
    /// A1:F1 give A1:F21 where the cells fill A1:F21). The workbook gets the sheet's hidden name _FilterDatabase for the
    /// range, as Excel gives it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The block around a cell has no row below its headers.</exception>
    public void AutoFilter(RangeRef range) => Filtering.TurnOn(this, range);

    /// <inheritdoc cref="AutoFilter(RangeRef)"/>
    public void AutoFilter(string range) => AutoFilter(RangeRef.Parse(range));

    /// <summary>
    /// Filters a column of the sheet's AutoFilter (turning it on over the range where it is off), or clears the column's
    /// filter where <paramref name="criteria"/> is null, as Excel's Range.AutoFilter with a field does; the filters of
    /// several columns all hold. A sheet has one AutoFilter: where it has one, the field counts in it, whatever the
    /// range (measured). The rows of the data that do not pass are hidden, all others shown, also rows hidden by hand
    /// (measured); the filter is written as Excel writes it (see <see cref="ColumnFilter"/>), the sheet marked as
    /// filtered while a column filters. The cells are taken as they were last calculated; the filter is not applied
    /// again when they change, until <see cref="ApplyFilter"/>.
    /// </summary>
    /// <param name="field">The column's number in the filter's range, from 1.</param>
    /// <exception cref="InvalidOperationException">
    /// Excel refuses it, the workbook unchanged: a field outside the range; a top filter of less than one or more than
    /// 500 cells or percent; a top filter or one by the average of a column without numbers.
    /// </exception>
    /// <exception cref="NotSupportedException">A filter by the icons of formats by condition (still to come).</exception>
    public void AutoFilter(RangeRef range, int field, ColumnFilter? criteria) => Filtering.Filter(this, range, field, criteria);

    /// <inheritdoc cref="AutoFilter(RangeRef, int, ColumnFilter?)"/>
    public void AutoFilter(string range, int field, ColumnFilter? criteria) => AutoFilter(RangeRef.Parse(range), field, criteria);

    /// <summary>
    /// Shows every row of the AutoFilter and takes the filters of its columns away; the filter stays on (Excel's
    /// ShowAllData). A sheet without a filter stays as it is.
    /// </summary>
    public void ShowAllData() => Filtering.ShowAll(this);

    /// <summary>
    /// Applies the AutoFilter again to what the cells hold now (Excel's AutoFilter.ApplyFilter): the top and the average
    /// are counted anew, periods of dates against the workbook's clock (<see cref="Workbook.Clock"/>).
    /// </summary>
    /// <exception cref="NotSupportedException">The filter has a column filtered by icons (still to come).</exception>
    public void ApplyFilter() => Filtering.Reapply(this);

    /// <summary>
    /// Turns the AutoFilter off: its rows are all shown, its filters gone; the name of its range stays, as Excel keeps
    /// it (measured). A sheet without a filter stays as it is.
    /// </summary>
    public void RemoveAutoFilter() => Filtering.Remove(this);

    /// <summary>
    /// Filters a list by a range of criteria as Excel's advanced filter does (Range.AdvancedFilter): in place, hiding
    /// the rows of the list that do not pass, or copying the rows that pass, with the headers, to another place. The
    /// first row of the list holds its headers; a single cell takes the block of cells around it. The criteria range's
    /// first row names columns of the list (letters in either case alike), each row below holds conditions that must
    /// all hold, and a row passes where one of those rows holds for it. A condition is a number or a logical value the
    /// cell equals; a text with an operator (=, &lt;&gt;, &lt;, &lt;=, &gt;, &gt;=) compares as a custom AutoFilter does,
    /// =text keeps the cells that are the text, wildcards and all; a text without one keeps the texts that begin with it.
    /// A formula under a label that names no column (or none) is written for the list's first row of data and holds for
    /// a row where a copy of it written for that row gives TRUE. With <paramref name="unique"/> rows alike in every
    /// cell pass once. Without criteria every row passes.
    /// </summary>
    /// <param name="list">The list with its headers.</param>
    /// <param name="criteria">The criteria with their labels; null for none.</param>
    /// <param name="copyTo">Where the rows that pass are copied: a cell, or a row of headers naming the columns copied; null filters in place.</param>
    /// <param name="unique">Whether rows alike in every cell pass once.</param>
    public void AdvancedFilter(RangeRef list, RangeRef? criteria, RangeRef? copyTo = null, bool unique = false) =>
        AdvancedFiltering.Filter(this, list, criteria, copyTo, unique);
}
