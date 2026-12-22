using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Sorts the rows of a range (or its columns) as Excel's Sort does, by up to 64 keys, measured against Excel 16:
    /// <list type="bullet">
    /// <item>The lines move whole between the range's first and last column (row): values, formulas, formats, notes
    /// and hyperlinks; formats by condition and data validations stay where they are. A formula is written for its new
    /// cell as a copy writes it (its relative references keep their distance, so =A4*2 moved to row 1 reads =A1*2,
    /// and one that would lead off the sheet is #REF!), except that a reference naming a sheet, even the formula's
    /// own, keeps naming the cells it named (=Other!A4 stays =Other!A4). References from elsewhere into the range stay
    /// as they are: they read the cells that come to stand there. Merged cells all of one size covering the range move
    /// as blocks of their lines.</item>
    /// <item>Values ascending: numbers, then texts (letters in either case alike, as formulas compare them), FALSE and
    /// TRUE, then error values, all alike; empty cells last, also descending. Lines alike by every key keep their
    /// order. See <see cref="SortField"/> for match case, custom lists, texts read as numbers, colors.</item>
    /// <item>Rows hidden (by hand or by a filter) stay where they are; the others are sorted among the places that are
    /// not hidden. Of the range only the part that holds cells is sorted, merged cells counted whole (A1:B1048576
    /// sorts A1:B4); a range without cells is left as it is.</item>
    /// <item>With <see cref="SortHeader.Yes"/> the first row stays. <see cref="SortHeader.Guess"/> guesses as Excel's
    /// Range.Sort does from the first two rows alone, column by column where both cells hold something: the first is a
    /// row of headers where a column has values of different kinds (a text over a number, a logical value over either),
    /// cells that look different in any way (bold, italic, fill, border, font, its size, color or underline,
    /// alignment, number format), or a text in capitals over one that is not (NAME over Apple; Name over apple is
    /// data). Excel's Sort object never guesses: there the guess is <see cref="SortHeader.No"/>. Columns sorted have
    /// no headers: the option is not heeded there, as in Excel.</item>
    /// <item>The sort is kept in the file as Excel keeps it (sortState), to be applied again by Excel's Reapply; a sort
    /// that guessed its headers as Excel's Range.Sort writes it, each key named by its first cell.</item>
    /// </list>
    /// The values sorted are those the cells hold now: calculate the workbook first where formulas changed. Excel
    /// refuses (and so does this, with an <see cref="InvalidOperationException"/> that leaves the workbook as it was) a
    /// key outside the range, part of an array formula (also one the range holds whole across lines that move, and a
    /// dynamic array's cells), a data table, a pivot table, merged cells of different sizes or merged cells beside cells
    /// that are not, and locked cells of a protected sheet.
    /// </summary>
    /// <exception cref="NotSupportedException">A key sorts by icons, which is still to come.</exception>
    public void Sort(RangeRef range, IReadOnlyList<SortField> keys, SortHeader header = SortHeader.No, bool matchCase = false, SortOrientation orientation = SortOrientation.Rows) =>
        Sorter.Sort(this, range, keys, header, matchCase, orientation);

    /// <summary>Sorts the rows of a range by keys (see <see cref="Sort(RangeRef, IReadOnlyList{SortField}, SortHeader, bool, SortOrientation)"/>).</summary>
    public void Sort(string range, params SortField[] keys) => Sort(RangeRef.Parse(range), keys);

    /// <summary>Whether a row is hidden, by hand or by a filter.</summary>
    internal bool RowHidden(int row)
    {
        Load();
        return Cells.Row(row) is { } line && (line.Flags & RowFlags.Hidden) != 0;
    }

    /// <summary>Whether a column is hidden.</summary>
    internal bool ColumnHidden(int column) => Column(column)?.Hidden ?? false;
}
