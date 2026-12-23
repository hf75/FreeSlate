using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

// What a filter keeps, column by column, its buttons, and the sort that is its own.
public sealed partial class Worksheet
{
    /// <summary>What a column of the AutoFilter keeps; null where the sheet has no filter or the column's keeps everything.</summary>
    /// <param name="field">The column's number in the filter, from 1.</param>
    public ColumnFilter? FilterOf(int field) => FilterReading.Of(Workbook, FilterReading.Column(Filtering.Markup(this), field));

    /// <summary>Whether rows are filtered: by the AutoFilter, by an advanced filter, or by the filter of a table on the sheet (Excel's FilterMode).</summary>
    public bool IsFiltered => Filtering.Filtered(this) || Tables.Any(Filtering.Filtered);

    /// <summary>Shows or hides the button of a column of the AutoFilter; what the column keeps stays as it is.</summary>
    /// <param name="field">The column's number in the filter, from 1.</param>
    /// <exception cref="InvalidOperationException">The sheet has no filter, or the filter no such column, or the sheet is protected.</exception>
    public void ShowFilterButton(int field, bool visible) => Filtering.Button(this, field, visible);

    /// <summary>Whether a column of the AutoFilter shows its button; false where the sheet has no filter.</summary>
    /// <param name="field">The column's number in the filter, from 1.</param>
    public bool ShowsFilterButton(int field) => Filtering.HasButton(Filtering.Markup(this), field);

    /// <summary>
    /// Sorts the rows of the AutoFilter's data by keys, as the buttons of the filter do (Excel's AutoFilter.Sort): the filter keeps the sort, the sheet's own stays
    /// what it was. A key names a column of the sheet (<see cref="SortField.Index"/>).
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet has no filter, or Excel refuses the sort: see <see cref="Sort(RangeRef, IReadOnlyList{SortField}, SortHeader, bool, SortOrientation)"/>.</exception>
    public void SortFilter(IReadOnlyList<SortField> keys, bool matchCase = false) => Filtering.Sort(this, keys, matchCase);

    /// <summary>
    /// Filters a list as <see cref="AdvancedFilter(RangeRef, RangeRef?, RangeRef?, bool)"/> does, with criteria on any sheet of the workbook, and copies the rows
    /// that pass to any of its sheets.
    /// </summary>
    /// <exception cref="ArgumentException">A sheet is one of another workbook.</exception>
    public void AdvancedFilter(RangeRef list, SheetRange? criteria, SheetRange? copyTo, bool unique = false)
    {
        if (criteria is { } test && test.Sheet.Workbook != Workbook || copyTo is { } place && place.Sheet.Workbook != Workbook)
            throw new ArgumentException("The criteria and the place to copy to lie in the workbook of the list.");
        AdvancedFiltering.Filter(this, list, criteria?.Range, copyTo?.Range, unique, criteria?.Sheet, copyTo?.Sheet);
    }
}
