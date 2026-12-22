using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>What Excel's Clear takes from cells.</summary>
public enum CellClear
{
    /// <summary>
    /// Values and formulas (Clear Contents), and with them the hyperlinks (measured: the link of C6 is gone once B2:C6
    /// is cleared of its contents); the cells keep their formats, notes and sparklines.
    /// </summary>
    Contents,

    /// <summary>Formats (Clear Formats): the cells' formats, merged ranges and formats by condition; values stay.</summary>
    Formats,

    /// <summary>Everything (Clear All): contents, formats, validations, hyperlinks, notes and sparklines.</summary>
    All,
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Copies a range of cells to a place on this sheet or another, as Excel's Copy with a destination does (the cells
    /// pasted with everything they have; nothing goes through the clipboard). The cells there take the values, formats
    /// and formulas of the range; a formula is written for its new cell as Excel writes it there: its relative
    /// coordinates keep their distance, its absolute ones stay, and a reference that would leave the sheet is #REF!
    /// (measured: =N1*2 at O1 for =A1*2 at B1 copied by 13 columns; =XFD1 copied two columns to the right is =#REF!).
    /// Merged ranges go along as far as the range reaches them; hyperlinks, notes and sparklines go along (a sparkline
    /// reading data as far from it as before, on the sheet it is copied to where it read its own); formats by condition
    /// are copied as formats of their own, joining rules alike, validations join those that read alike; what the cells
    /// written over had goes. A table the range holds whole is copied as a new table, named as Excel names it
    /// (measured: Sales gives Sales3), and the copied formulas name the new table; copied onto another table, its cells
    /// become that table's, which grows down to hold them. A header given a value names its column by it, as text; a
    /// header emptied names it anew (Column1, in German Spalte1), and the formulas naming the column follow. References
    /// elsewhere stay as they are: a copy writes over cells, it does not move them. Excel refuses (and so does this,
    /// with an <see cref="InvalidOperationException"/> that leaves the workbook as it was) to write over part of a
    /// merged range, an array formula or a data table, over cells of a pivot table, or over locked cells of a protected
    /// sheet.
    /// </summary>
    public void CopyCells(RangeRef range, Worksheet target, CellRef destination)
    {
        Same(target);
        RangeEditor.Copy(this, Checked(range), target, destination);
    }

    /// <summary>Copies a range of cells to a place on this sheet, as <see cref="CopyCells(RangeRef, Worksheet, CellRef)"/> does.</summary>
    public void CopyCells(RangeRef range, CellRef destination) => CopyCells(range, this, destination);

    /// <summary>Copies cells by their names ("A1:C5" to "M30").</summary>
    public void CopyCells(string range, string destination) => CopyCells(RangeRef.Parse(range), this, CellRef.Parse(destination));

    /// <summary>Copies cells by their names to another sheet.</summary>
    public void CopyCells(string range, Worksheet target, string destination) => CopyCells(RangeRef.Parse(range), target, CellRef.Parse(destination));

    /// <summary>
    /// Moves a range of cells to a place on this sheet or another, as Excel's Cut with a destination does: the cells go
    /// there with everything they have and the range is left empty, and every reference of the workbook to the cells
    /// moved follows them (formulas on all sheets, defined names whose coordinates are absolute, formats by condition,
    /// validations, charts). A reference to the cells written over becomes #REF!. An area the range takes all across at
    /// one of its edges reaches from the rest of it to the edge's new place, on the same sheet and across its lines
    /// (measured: B5:C10 is B2:C10 once B5:C6 is moved to B2, B7:C10 once moved to B8); a formula moved keeps naming the
    /// cells it named (measured: =A1 moved to another sheet reads =Sheet1!A1). Merged ranges, hyperlinks, notes and
    /// sparklines go along, to another sheet too; tables the range holds whole go along (and are gone where they land
    /// on another table, which takes their cells); part of a table may be moved, its emptied headers named anew. Cells
    /// moved onto part of a merged range undo it (measured: A43:G43 is no more once A1:B3 is moved to A42). Excel
    /// refuses, and so does this, to move part of a merged range, an array formula or a data table, cells of a pivot
    /// table, or a range reaching into two tables of which it holds one in part; and, as with a copy, to write over
    /// part of an array formula or a data table, cells of a pivot table, or locked cells of a protected sheet.
    /// </summary>
    public void MoveCells(RangeRef range, Worksheet target, CellRef destination)
    {
        Same(target);
        RangeEditor.Move(this, Checked(range), target, destination);
    }

    /// <summary>Moves a range of cells to a place on this sheet, as <see cref="MoveCells(RangeRef, Worksheet, CellRef)"/> does.</summary>
    public void MoveCells(RangeRef range, CellRef destination) => MoveCells(range, this, destination);

    /// <summary>Moves cells by their names ("A1:B3" to "M40").</summary>
    public void MoveCells(string range, string destination) => MoveCells(RangeRef.Parse(range), this, CellRef.Parse(destination));

    /// <summary>Moves cells by their names to another sheet.</summary>
    public void MoveCells(string range, Worksheet target, string destination) => MoveCells(RangeRef.Parse(range), target, CellRef.Parse(destination));

    /// <summary>
    /// Clears a range of cells as Excel's Clear does: their contents, their formats, or everything. References to the
    /// cells stay as they are. Formats by condition and validations lose the cells cleared and are written for their
    /// first cell anew (measured: B2:B20 with B2&gt;A2 is B4:B20 with B4&gt;A4 once A1:C3 is cleared of everything).
    /// Headers of tables cleared name their columns anew (measured: Calc[Base] is Calc[Spalte1] once its header is
    /// cleared), and a calculated column whose data cells are all cleared calculates no more. Excel refuses, and so does
    /// this, to clear part of a merged range (of its contents or its formats), the contents of part of an array formula
    /// or a data table, cells of a pivot table, and anything of locked cells of a protected sheet.
    /// </summary>
    public void ClearCells(RangeRef range, CellClear what = CellClear.All) => RangeEditor.Clear(this, Checked(range), what);

    /// <summary>Clears cells by their names ("A1:C3").</summary>
    public void ClearCells(string range, CellClear what = CellClear.All) => ClearCells(RangeRef.Parse(range), what);

    void Same(Worksheet target)
    {
        ArgumentNullException.ThrowIfNull(target);
        if (!ReferenceEquals(target.Workbook, Workbook))
            throw new ArgumentException("The sheet belongs to another workbook.", nameof(target));
    }

    internal static RangeRef Checked(RangeRef range)
    {
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        if (range.LastRow < range.Row || range.LastColumn < range.Column)
            throw new ArgumentException("A range's last cell lies below and right of its first.", nameof(range));
        return range;
    }

    /// <summary>The format of a cell the sheet does not have: its row's, else its column's, else the default.</summary>
    internal int Inherited(int row, int column) => InheritedFormat(row, column);

    /// <summary>The format of a column's empty cells.</summary>
    internal int ColumnStyle(int column) => Column(column)?.Style ?? 0;
}
