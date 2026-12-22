using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>The sheet's tables.</summary>
    public IEnumerable<Table> Tables => Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, this));

    /// <summary>
    /// Makes a table of a range as Excel's ListObjects.Add does, with Excel's usual style and its filter turned on.
    /// </summary>
    /// <param name="range">The cells of the table, its headers and all.</param>
    /// <param name="name">The name formulas use; null gives Excel's next one (Table1).</param>
    /// <param name="headers">Whether the first row holds the headers; without them the cells go down a row to make room for new ones.</param>
    /// <exception cref="InvalidOperationException">
    /// Excel refuses it, the workbook unchanged: a table over another, over an array formula of several cells or a pivot
    /// table, on a protected sheet, or a name that is none or taken.
    /// </exception>
    public Table AddTable(RangeRef range, string? name = null, bool headers = true) => TableMaker.Make(this, range, name, headers);

    /// <inheritdoc cref="AddTable(RangeRef, string?, bool)"/>
    public Table AddTable(string range, string? name = null, bool headers = true) => AddTable(RangeRef.Parse(range), name, headers);
}
