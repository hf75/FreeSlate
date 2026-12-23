using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

/// <summary>Which way cells move where cells are put in (down, right) or taken out (up, left), as Excel's Insert and Delete shift them.</summary>
public enum CellShift
{
    Down,
    Right,
    Up,
    Left,
}

/// <summary>Which formats rows, columns and cells that are put in take, as Excel's Insert Options has it.</summary>
public enum InsertFormat
{
    /// <summary>Those of the row above or the column to the left, as Excel does it where nothing else is said.</summary>
    Before,
    /// <summary>Those of the row below or the column to the right.</summary>
    After,
    /// <summary>None: neither formats nor a height or width.</summary>
    None,
}

public sealed partial class Worksheet
{
    /// <summary>
    /// Puts in empty rows before a row (counted from zero), as Excel's Insert of whole rows does: the rows from there on
    /// move down, and every reference of the workbook to their cells moves with them (formulas on all sheets, defined
    /// names, conditional formats, validations, merged cells, hyperlinks, the filter, tables, drawings, charts, notes,
    /// page breaks); a range that reaches across the place grows. The new rows take the format and height of the row
    /// above them. Excel refuses (and so does this, with an <see cref="InvalidOperationException"/> that leaves the
    /// workbook as it was) where the rows would cut an array formula, a data table (its results with the row and the
    /// column of its inputs and formulas before them) or a pivot table apart, or push cells that hold something off
    /// the sheet (measured: anything in row 1,048,576 refuses any row put in), and on a protected sheet whose
    /// protection does not allow it.
    /// </summary>
    public void InsertRows(int row, int count = 1) => Lines(true, true, row, count);

    /// <summary>Puts in empty rows before a row, as <see cref="InsertRows(int, int)"/> does, with the formats of the row above them, of the one below them, or without any.</summary>
    public void InsertRows(int row, int count, InsertFormat format) => Lines(true, true, row, count, format);

    /// <summary>
    /// Takes out rows (counted from zero), as Excel's Delete of whole rows does: the rows below move up, references to
    /// cells of the rows taken out become #REF!, and a range that reaches into them loses those rows. Refused where it
    /// would cut an array formula, a data table or a pivot table apart (a data table's results taken out whole are
    /// not), take a table's header row and leave the rest of it, or where the sheet's protection does not allow it.
    /// </summary>
    public void DeleteRows(int row, int count = 1) => Lines(true, false, row, count);

    /// <summary>
    /// Puts in empty columns before a column (counted from zero), as Excel's Insert of whole columns does: what
    /// <see cref="InsertRows"/> does with rows, with columns; the new columns take the width and format of the column
    /// before them, and a table the columns are put into gets new columns of its own.
    /// </summary>
    public void InsertColumns(int column, int count = 1) => Lines(false, true, column, count);

    /// <summary>Puts in empty columns before a column, as <see cref="InsertColumns(int, int)"/> does, with the formats of the column to their left, of the one to their right, or without any.</summary>
    public void InsertColumns(int column, int count, InsertFormat format) => Lines(false, true, column, count, format);

    /// <summary>
    /// Takes out columns (counted from zero), as Excel's Delete of whole columns does: what <see cref="DeleteRows"/>
    /// does with rows, with columns; a table's columns taken out leave the table, and references to them become #REF!.
    /// </summary>
    public void DeleteColumns(int column, int count = 1) => Lines(false, false, column, count);

    /// <summary>
    /// Puts in empty cells where a range is, as Excel's Insert of cells does, shifting the cells there and those beyond
    /// them in the range's columns down (or in its rows right); references move with the cells, and a merged range only
    /// partly shifted is merged no longer. Besides the refusals of <see cref="InsertRows"/>, Excel refuses to shift part
    /// of a table, cells of a pivot table, any cells of a protected sheet, and cells put in to the right through the
    /// sheet's filter (measured: A16 to the right in the filter A1:E32; C16:D16 down is done).
    /// </summary>
    public void InsertCells(RangeRef range, CellShift shift = CellShift.Down) => InsertCells(range, shift, InsertFormat.Before);

    /// <summary>Puts in empty cells, as <see cref="InsertCells(RangeRef, CellShift)"/> does, with the formats of the cells before them (above, or to the left), of those behind them, or without any.</summary>
    public void InsertCells(RangeRef range, CellShift shift, InsertFormat format)
    {
        if (shift is not (CellShift.Down or CellShift.Right))
            throw new ArgumentException("Cells put in shift down or right.", nameof(shift));
        Band(range, shift == CellShift.Down, true, format);
    }

    public void InsertCells(string range, CellShift shift = CellShift.Down) => InsertCells(RangeRef.Parse(range), shift);

    /// <summary>
    /// Takes out the cells of a range, as Excel's Delete of cells does, shifting the cells below them in the range's
    /// columns up (or right of them in its rows left); references to the cells taken out become #REF!, and others move
    /// with their cells. Cells of a table take their rows out of the table where they shift up, and their columns where
    /// they shift left (measured: Excel's Delete of A3:A4 to the left in the table A1:B5 leaves the table A1:A5, of
    /// C2:D2 up in A1:E10 the table A1:E9). Refused as <see cref="InsertCells(RangeRef, CellShift)"/> is.
    /// </summary>
    public void DeleteCells(RangeRef range, CellShift shift = CellShift.Up)
    {
        if (shift is not (CellShift.Up or CellShift.Left))
            throw new ArgumentException("Cells taken out shift up or left.", nameof(shift));
        if (Workbook.Tables.FirstOrDefault(t => ReferenceEquals(t.Sheet, this) && t.Range.Contains(range)) is { } table)
        {
            range = shift == CellShift.Left
                ? new RangeRef(table.Range.Row, range.Column, table.Range.LastRow, range.LastColumn)
                : new RangeRef(range.Row, table.Range.Column, range.LastRow, table.Range.LastColumn);
        }
        Band(range, shift == CellShift.Up, false);
    }

    public void DeleteCells(string range, CellShift shift = CellShift.Up) => DeleteCells(RangeRef.Parse(range), shift);

    void Lines(bool rows, bool insert, int at, int count, InsertFormat format = InsertFormat.Before)
    {
        var max = rows ? Grid.Rows : Grid.Columns;
        if ((uint)at >= max)
            throw new ArgumentOutOfRangeException(rows ? "row" : "column", at, rows ? "A sheet has 1,048,576 rows, counted from zero." : "A sheet has 16,384 columns, counted from zero.");
        if (count < 1 || count > max - at)
            throw new ArgumentOutOfRangeException(nameof(count), count, "The lines put in or taken out lie on the sheet.");
        PutIn(new LineEdit(this, rows, insert, at, count, 0, rows ? Grid.Columns - 1 : Grid.Rows - 1) { Plain = format != InsertFormat.Before, Behind = format == InsertFormat.After });
    }

    void Band(RangeRef range, bool rows, bool insert, InsertFormat format = InsertFormat.Before)
    {
        if (!range.First.IsValid || !range.Last.IsValid)
            throw new ArgumentOutOfRangeException(nameof(range), range, "The range lies off the sheet.");
        var edit = rows
            ? new LineEdit(this, true, insert, range.Row, range.Rows, range.Column, range.LastColumn) { Plain = format != InsertFormat.Before, Behind = format == InsertFormat.After }
            : new LineEdit(this, false, insert, range.Column, range.Columns, range.Row, range.LastRow) { Plain = format != InsertFormat.Before, Behind = format == InsertFormat.After };
        PutIn(edit);
    }

    static void PutIn(LineEdit edit)
    {
        if (TableEditor.Emptied(edit) is { Count: > 0 } emptied)
        {
            TableEditor.Empty(edit, emptied);
            return;
        }
        CellEditor.Apply(edit);
        if (!edit.Behind || edit.Last >= edit.Max)
            return;
        // Formats by condition and validations of the line behind reach over the ones put in, as those of the line before do otherwise.
        var (first, last) = (edit.At, edit.Last);
        var made = edit.Rows ? new RangeRef(first, edit.BandFirst, last, edit.BandLast) : new RangeRef(edit.BandFirst, first, edit.BandLast, last);
        var like = edit.Rows ? made with { Row = last + 1, LastRow = last + 1 } : made with { Column = last + 1, LastColumn = last + 1 };
        SheetMarkup.Extend(edit.Sheet, like, made, edit.Rows, SheetMarkup.Kinds.Conditions | SheetMarkup.Kinds.Validations);
        edit.Sheet.MarkupChanged();
    }

    /// <summary>The markup beside the cells changed: what was read from it (columns, merged cells, conditional formats) is read anew when asked for.</summary>
    internal void MarkupChanged()
    {
        columns = null;
        merged = null;
        conditions = null;
        ignoring = null;
        lotus = null;
    }
}
