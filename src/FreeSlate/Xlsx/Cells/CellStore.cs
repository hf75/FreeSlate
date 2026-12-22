using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Cells;

[Flags]
enum CellFlags : byte
{
    None = 0,
    /// <summary>The cell has a formula (see Cell.Formula).</summary>
    Formula = 1,
    /// <summary>The cell is the first of an array formula's range (see Worksheet.Arrays).</summary>
    ArrayAnchor = 2,
    /// <summary>The cell's value is that of an array formula entered elsewhere, or spilled from one.</summary>
    ArrayPart = 4,
    /// <summary>The cell is the first of a data table's range (see Worksheet.DataTables).</summary>
    TableAnchor = 8,
    /// <summary>The cell has what few cells have (see Worksheet.Extras).</summary>
    Extra = 16,
    /// <summary>The formula is calculated with every calculation (ca).</summary>
    Always = 32,
    /// <summary>The value is to be calculated anew.</summary>
    Dirty = 64,
    /// <summary>The value is being calculated: a formula that comes back to such a cell runs in a circle.</summary>
    Busy = 128,
}

/// <summary>A formula's text value with the formula: a cell has room for one of the two, see Cell.Item.</summary>
sealed class TextResult(Formula formula, object text)
{
    public readonly Formula Formula = formula;

    /// <summary>The text, a string.</summary>
    public object Text = text;
}

/// <summary>
/// A cell as a sheet stores it, 24 bytes: its value (a number, or 0 or 1 for a logical value, or an error's code, in
/// Number; a text, a string or a RichText, in Item), its formula (in Item, with a text value in a TextResult), the
/// index of its format and its column.
/// </summary>
struct Cell
{
    public double Number;
    public object? Item;
    public int Style;
    public ushort Column;
    public ValueKind Kind;
    public CellFlags Flags;

    public readonly bool HasFormula => (Flags & CellFlags.Formula) != 0;

    public readonly Formula? Formula => (Flags & CellFlags.Formula) == 0 ? null : Item as Formula ?? ((TextResult)Item!).Formula;

    /// <summary>A text value as it is stored: a string or a RichText; null for other values.</summary>
    public readonly object? TextItem => Kind != ValueKind.Text ? null : (Flags & CellFlags.Formula) == 0 ? Item : ((TextResult)Item!).Text;

    public readonly CellValue Value => Kind switch
    {
        ValueKind.Number => CellValue.From(Number),
        ValueKind.Text => CellValue.From(TextItem as string ?? TextItem!.ToString()!),
        ValueKind.Logical => CellValue.From(Number != 0),
        ValueKind.Error => CellValue.From((CellError)(byte)Number),
        _ => CellValue.Empty,
    };

    /// <summary>Gives the cell a value and leaves it its formula.</summary>
    public void SetValue(in CellValue value)
    {
        var formula = Formula;
        Kind = value.Kind;
        switch (value.Kind)
        {
            case ValueKind.Text:
                Number = 0;
                Item = formula == null ? value.Text : new TextResult(formula, value.Text);
                break;
            case ValueKind.Error:
                Number = (double)value.Error;
                Item = formula;
                break;
            default:
                Number = value.Number;
                Item = formula;
                break;
        }
    }

    /// <summary>Gives the cell a text as it is stored (a string or a RichText) and leaves it its formula.</summary>
    public void SetText(object text)
    {
        var formula = Formula;
        Kind = ValueKind.Text;
        Number = 0;
        Item = formula == null ? text : new TextResult(formula, text);
    }

    /// <summary>Gives the cell a formula, or takes it away with null, and leaves it its value.</summary>
    public void SetFormula(Formula? formula)
    {
        var text = TextItem;
        if (formula == null)
        {
            Flags &= ~(CellFlags.Formula | CellFlags.Always);
            Item = text;
        }
        else
        {
            Flags |= CellFlags.Formula;
            Item = text == null ? formula : new TextResult(formula, text);
        }
    }
}

[Flags]
enum RowFlags : byte
{
    None = 0,
    Hidden = 1,
    /// <summary>The height was set, not measured from what the row holds.</summary>
    CustomHeight = 2,
    /// <summary>The row has a format of its own (Style) that its empty cells show.</summary>
    CustomFormat = 4,
    Collapsed = 8,
    ThickTop = 16,
    ThickBottom = 32,
    Phonetic = 64,
}

/// <summary>A row: its cells in the order of their columns, and what the row itself is given.</summary>
sealed class Row
{
    public Cell[] Cells = [];
    public int Count;

    /// <summary>The height in points, NaN where the row has none of its own.</summary>
    public double Height = double.NaN;

    /// <summary>The distance from the text's baseline to the row's lower edge in points (x14ac:dyDescent), NaN where it is not given.</summary>
    public double Descent = double.NaN;

    public int Style;
    public RowFlags Flags;
    public byte OutlineLevel;

    /// <summary>Whether the row says nothing: no cells and nothing given to the row itself.</summary>
    public bool IsBlank => Count == 0 && !HasProperties;

    public bool HasProperties => !double.IsNaN(Height) || Flags != RowFlags.None || Style != 0 || OutlineLevel != 0;

    /// <summary>The place of a column's cell among the row's cells, or the complement of the place it would be put at.</summary>
    public int Find(int column)
    {
        var cells = Cells;
        var count = Count;
        if (count == 0)
            return ~0;
        // Cells side by side from the first on: the place is the distance.
        var first = cells[0].Column;
        var offset = column - first;
        if (offset < 0)
            return ~0;
        if (cells[count - 1].Column - first == count - 1)
            return offset < count ? offset : ~count;
        var (low, high) = (0, count - 1);
        while (low <= high)
        {
            var middle = (low + high) >>> 1;
            var at = cells[middle].Column;
            if (at == column)
                return middle;
            if (at < column)
                low = middle + 1;
            else
                high = middle - 1;
        }
        return ~low;
    }

    /// <summary>The column's cell, made empty where the row has none.</summary>
    public ref Cell Ensure(int column)
    {
        var count = Count;
        // Cells mostly come in order: after the last one.
        if (count > 0 && Cells[count - 1].Column < column || count == 0)
            return ref InsertAt(count, column);
        var index = Find(column);
        if (index >= 0)
            return ref Cells[index];
        return ref InsertAt(~index, column);
    }

    ref Cell InsertAt(int index, int column)
    {
        if (Count == Cells.Length)
            Array.Resize(ref Cells, Count == 0 ? 4 : Count * 2);
        if (index < Count)
            Array.Copy(Cells, index, Cells, index + 1, Count - index);
        Count++;
        Cells[index] = new Cell { Column = (ushort)column };
        return ref Cells[index];
    }

    public void RemoveAt(int index)
    {
        Count--;
        if (index < Count)
            Array.Copy(Cells, index + 1, Cells, index, Count - index);
        Cells[Count] = default;
    }

    /// <summary>Gives back the room the row does not need.</summary>
    public void Trim()
    {
        if (Cells.Length > Count)
            Array.Resize(ref Cells, Count);
    }
}

/// <summary>
/// The cells of a sheet, row by row: a table of rows by their number, each with its cells in the order of their columns.
/// Only the rows and cells the sheet has are there: a million rows of twenty numbers each take half a gigabyte, an
/// empty sheet nothing. A row is there when it has cells, is given something itself (a height, a format), or the file
/// lists it; such a row counts as used.
/// </summary>
sealed partial class CellStore
{
    Row?[] rows = [];

    /// <summary>One more than the number of the last row there is.</summary>
    public int RowCount { get; private set; }

    /// <summary>Whether rows the sheet says nothing of are hidden, so that a row made anew is, too.</summary>
    public bool HidesNew;

    public Row? Row(int row) => (uint)row < (uint)RowCount ? rows[row] : null;

    public Row EnsureRow(int row)
    {
        if (row >= rows.Length)
            Array.Resize(ref rows, Math.Min(Grid.Rows, Math.Max(row + 1, Math.Max(16, rows.Length * 2))));
        if (row >= RowCount)
            RowCount = row + 1;
        return rows[row] ??= new Row { Flags = HidesNew ? RowFlags.Hidden : RowFlags.None };
    }

    /// <summary>A cell, a null reference (Unsafe.IsNullRef) where the sheet has none there.</summary>
    public ref Cell Find(int row, int column)
    {
        if (Row(row) is { } cells && cells.Find(column) is >= 0 and var index)
            return ref cells.Cells[index];
        return ref Unsafe.NullRef<Cell>();
    }

    public bool TryGet(int row, int column, out Cell cell)
    {
        ref var found = ref Find(row, column);
        if (Unsafe.IsNullRef(ref found))
        {
            cell = default;
            return false;
        }
        cell = found;
        return true;
    }

    public ref Cell Ensure(int row, int column) => ref EnsureRow(row).Ensure(column);

    public bool Remove(int row, int column)
    {
        if (Row(row) is not { } cells || cells.Find(column) is not (>= 0 and var index))
            return false;
        cells.RemoveAt(index);
        return true;
    }

    /// <summary>Takes a row away that says nothing any more, and counts the rows anew.</summary>
    public void Drop(int row)
    {
        if ((uint)row >= (uint)RowCount)
            return;
        rows[row] = null;
        while (RowCount > 0 && rows[RowCount - 1] == null)
            RowCount--;
    }

    /// <summary>
    /// The rectangle around all cells and all rows there are (a row without cells reaches as far as the cells of the
    /// others, or is one cell wide); null for a sheet without cells and rows.
    /// </summary>
    public RangeRef? Bounds()
    {
        var (top, bottom, left, right) = (-1, -1, int.MaxValue, -1);
        for (var r = 0; r < RowCount; r++)
        {
            if (rows[r] is not { } row)
                continue;
            if (top < 0)
                top = r;
            bottom = r;
            if (row.Count == 0)
                continue;
            left = Math.Min(left, row.Cells[0].Column);
            right = Math.Max(right, row.Cells[row.Count - 1].Column);
        }
        return top < 0 ? null : right < 0 ? new RangeRef(top, 0, bottom, 0) : new RangeRef(top, left, bottom, right);
    }

    /// <summary>The number of cells.</summary>
    public long Count()
    {
        long count = 0;
        for (var r = 0; r < RowCount; r++)
            count += rows[r]?.Count ?? 0;
        return count;
    }

    /// <summary>Gives back the room the rows do not need, after loading.</summary>
    public void Trim()
    {
        for (var r = 0; r < RowCount; r++)
            rows[r]?.Trim();
        if (rows.Length > RowCount + 16)
            Array.Resize(ref rows, RowCount);
    }
}
