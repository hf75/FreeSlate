using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Calc.Cubes;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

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

/// <summary>A formula's text or rich value with the formula: a cell has room for one of the two, see Cell.Item.</summary>
sealed class TextResult(Formula formula, object text)
{
    public readonly Formula Formula = formula;

    /// <summary>The text, a string, or a RichValue; what a cube function gave (CubeResult), beside a number too.</summary>
    public object Text = text;
}

/// <summary>
/// A cell as a sheet stores it, 24 bytes: its value (a number, or 0 or 1 for a logical value, or an error's code, in
/// Number; a text, a string or a RichText, in Item; a rich value, whatever kind of value stands for it, in Item too),
/// its formula (in Item, with a text or a rich value in a TextResult), the index of its format and its column.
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

    /// <summary>
    /// What a cell holds beside its number and its formula: a text (a string or a RichText), a RichValue, for a text or a number a cube function gave a
    /// CubeResult, which has the text too, or nothing.
    /// </summary>
    public readonly object? Held => (Flags & CellFlags.Formula) == 0 ? Item : (Item as TextResult)?.Text;

    /// <summary>What stands behind a text or a number a cube function gave; null for every other value.</summary>
    public readonly CubeResult? Cube => Item == null ? null : Held as CubeResult;

    /// <summary>A text value as it is stored: a string or a RichText; null for other values.</summary>
    public readonly object? TextItem => Kind != ValueKind.Text ? null : Held switch { RichValue rich => rich.Basic.Text, CubeResult cube => cube.Text, var held => held };

    /// <summary>The rich value a cell holds, null for a plain value.</summary>
    public readonly RichValue? Rich => Item == null ? null : Held as RichValue;

    /// <summary>The error a file says the cell holds, for those who do not know the newer ones.</summary>
    public readonly CellError StoredError => Rich?.Older ?? (CellError)(byte)Number;

    public readonly CellValue Value => Rich is { } rich ? CellValue.From(rich) : Kind switch
    {
        ValueKind.Number => CellValue.From(Number),
        ValueKind.Text => CellValue.From(TextItem as string ?? TextItem!.ToString()!),
        ValueKind.Logical => CellValue.From(Number != 0),
        ValueKind.Error => CellValue.From((CellError)(byte)Number),
        _ => CellValue.Empty,
    };
}

/// <summary>What changes a cell; these take a cell that may be written to, so that none given to be read is changed in a copy.</summary>
static class CellWriting
{
    /// <summary>
    /// Gives the cell a value and leaves it its formula. A cell's own text ends after 32,767 characters, and a number that is none (NaN, one without end) is #NUM!, as
    /// where a program gives Excel such values (measured).
    /// </summary>
    public static void SetValue(this ref Cell cell, in CellValue value)
    {
        var formula = cell.Formula;
        if (value.Kind == ValueKind.Number && !double.IsFinite(value.Number))
        {
            (cell.Kind, cell.Number, cell.Item) = (ValueKind.Error, (double)CellError.Number, formula);
            return;
        }
        cell.Kind = value.Kind;
        if (value.Rich is { } rich)
        {
            cell.Number = value.Kind == ValueKind.Error ? (double)value.Error : value.Number;
            cell.Item = formula == null ? rich : new TextResult(formula, rich);
            return;
        }
        switch (value.Kind)
        {
            case ValueKind.Text:
                cell.Number = 0;
                cell.Item = formula == null ? Openable.Text(value.Text) : new TextResult(formula, value.Text);
                break;
            case ValueKind.Error:
                cell.Number = (double)value.Error;
                cell.Item = formula;
                break;
            default:
                cell.Number = value.Number;
                cell.Item = formula;
                break;
        }
    }

    /// <summary>Gives the cell a text as it is stored (a string or a RichText) and leaves it its formula.</summary>
    public static void SetText(this ref Cell cell, object text)
    {
        var formula = cell.Formula;
        cell.Kind = ValueKind.Text;
        cell.Number = 0;
        cell.Item = formula == null ? text : new TextResult(formula, text);
    }

    /// <summary>Gives the cell a text or a number with what stands behind it in a cube, and leaves it its formula.</summary>
    public static void SetCube(this ref Cell cell, ValueKind kind, double number, CubeResult cube)
    {
        var formula = cell.Formula;
        (cell.Kind, cell.Number) = (kind, kind == ValueKind.Text ? 0 : number);
        cell.Item = formula == null ? cube : new TextResult(formula, cube);
    }

    /// <summary>
    /// Gives a cell read from a file the rich value its metadata names; false where the cell says another value than the
    /// one that stands for it. An error of which the file says no more than which it is becomes a plain one.
    /// </summary>
    public static bool Hold(this ref Cell cell, RichValue rich)
    {
        if (cell.Kind != rich.Basic.Kind || cell.Item is RichText)
            return false;
        if (rich.Error is { } error)
        {
            cell.Number = (double)error;
            if (rich.IsPlainError)
                return true;
        }
        else if (cell.Kind == ValueKind.Text ? rich.Basic.Text != cell.Item as string : cell.Kind != ValueKind.Error && rich.Basic.Number != cell.Number)
            return false;
        cell.Item = rich;
        return true;
    }

    /// <summary>Gives the cell a formula, or takes it away with null, and leaves it its value.</summary>
    public static void SetFormula(this ref Cell cell, Formula? formula)
    {
        var text = cell.Held;
        if (formula == null)
        {
            cell.Flags &= ~(CellFlags.Formula | CellFlags.Always);
            cell.Item = text;
        }
        else
        {
            cell.Flags |= CellFlags.Formula;
            cell.Item = text == null ? formula : new TextResult(formula, text);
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
    /// <summary>In a sheet that sets a height for its rows: this one is as high as its cells need where it is given none (see Fitting.Opened).</summary>
    Fitted = 128,
}

/// <summary>
/// A row as it is read: its cells in the order of their columns, and what the row itself is given. What changes a row
/// asks the store for it (see CellStore.Edit), which gives it as an <see cref="OwnRow"/>.
/// </summary>
abstract class Row
{
    // The cells with room for more behind them; the calculation, whose results nobody keeps, writes here.
    internal Cell[] Items = [];
    protected int count, style;
    protected double height = double.NaN, descent = double.NaN;
    protected RowFlags flags;
    protected byte outlineLevel;

    /// <summary>The stretch of the journal in which the row was last kept as it was (see Journal).</summary>
    internal int Kept;

    public int Count => count;

    public ReadOnlySpan<Cell> Cells => new(Items, 0, count);

    /// <summary>The height in points, NaN where the row has none of its own.</summary>
    public double Height => height;

    /// <summary>Its own height on a screen of 96 dots per inch: the whole pixels in it, of which a twentieth of a point may be missing (measured).</summary>
    public int Pixels => (int)((Math.Round(height * 20) + 1) / 15);

    /// <summary>The distance from the text's baseline to the row's lower edge in points (x14ac:dyDescent), NaN where it is not given.</summary>
    public double Descent => descent;

    public int Style => style;
    public RowFlags Flags => flags;
    public byte OutlineLevel => outlineLevel;

    /// <summary>Whether the row says nothing: no cells and nothing given to the row itself.</summary>
    public bool IsBlank => count == 0 && !HasProperties;

    public bool HasProperties => !double.IsNaN(height) || flags != RowFlags.None || style != 0 || outlineLevel != 0;

    /// <summary>The place of a column's cell among the row's cells, or the complement of the place it would be put at.</summary>
    public int Find(int column)
    {
        var cells = Items;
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
}

/// <summary>A row as it is changed.</summary>
sealed class OwnRow : Row
{
    public new Span<Cell> Cells => new(Items, 0, count);
    public new double Height { get => height; set => height = value; }
    public new double Descent { get => descent; set => descent = value; }
    public new int Style { get => style; set => style = value; }
    public new RowFlags Flags { get => flags; set => flags = value; }
    public new byte OutlineLevel { get => outlineLevel; set => outlineLevel = value; }

    /// <summary>The column's cell, made empty where the row has none.</summary>
    public ref Cell Ensure(int column)
    {
        // Cells mostly come in order: after the last one.
        if (count > 0 && Items[count - 1].Column < column || count == 0)
            return ref InsertAt(count, column);
        var index = Find(column);
        if (index >= 0)
            return ref Items[index];
        return ref InsertAt(~index, column);
    }

    ref Cell InsertAt(int index, int column)
    {
        if (count == Items.Length)
            Array.Resize(ref Items, count == 0 ? 4 : count * 2);
        if (index < count)
            Array.Copy(Items, index, Items, index + 1, count - index);
        count++;
        Items[index] = new Cell { Column = (ushort)column };
        return ref Items[index];
    }

    public void RemoveAt(int index) => RemoveAt(index, 1);

    /// <summary>Takes cells away that stand one after the other.</summary>
    public void RemoveAt(int index, int number)
    {
        Array.Copy(Items, index + number, Items, index, count - index - number);
        Array.Clear(Items, count - number, number);
        count -= number;
    }

    /// <summary>Gives back the room the row does not need.</summary>
    public void Trim()
    {
        if (Items.Length > count)
            Array.Resize(ref Items, count);
    }

    /// <summary>What a row holds, to be kept and put back.</summary>
    public readonly record struct Content(Cell[] Cells, double Height, double Descent, int Style, RowFlags Flags, byte OutlineLevel);

    /// <summary>What the row holds, copied.</summary>
    public Content Copy() => new([.. Cells], height, descent, style, flags, outlineLevel);

    /// <summary>Gives the row another content and gives back the one it had.</summary>
    public Content Exchange(Content content)
    {
        var had = new Content(count == Items.Length ? Items : [.. Cells], height, descent, style, flags, outlineLevel);
        (Items, count, height, descent, style, flags, outlineLevel) = (content.Cells, content.Cells.Length, content.Height, content.Descent, content.Style, content.Flags, content.OutlineLevel);
        return had;
    }
}

/// <summary>
/// The cells of a sheet, row by row: a table of rows by their number, each with its cells in the order of their columns.
/// Only the rows and cells the sheet has are there: a million rows of twenty numbers each take half a gigabyte, an
/// empty sheet nothing. A row is there when it has cells, is given something itself (a height, a format), or the file
/// lists it; such a row counts as used.
/// Rows and cells are given to be read; what changes them asks for them to be changed (Edit, Ensure), and where a
/// journal is kept the row is put down there first as it was.
/// </summary>
sealed partial class CellStore(Worksheet sheet)
{
    OwnRow?[] rows = [];

    /// <summary>The sheet whose cells these are.</summary>
    public readonly Worksheet Sheet = sheet;

    /// <summary>Keeps what the rows held before they are changed, where somebody wants to know.</summary>
    public Journal? Journal;

    /// <summary>The stretch of the journal that has kept the whole table of rows.</summary>
    public int Kept;

    /// <summary>One more than the number of the last row there is.</summary>
    public int RowCount { get; private set; }

    /// <summary>Whether rows the sheet says nothing of are hidden, so that a row made anew is, too.</summary>
    public bool HidesNew;

    public Row? Row(int row) => (uint)row < (uint)RowCount ? rows[row] : null;

    /// <summary>A row to be changed, null where there is none.</summary>
    public OwnRow? Edit(int row)
    {
        if ((uint)row >= (uint)RowCount || rows[row] is not { } found)
            return null;
        Journal?.Keep(this, row, found);
        return found;
    }

    /// <summary>A row to be changed, made where there is none.</summary>
    public OwnRow EnsureRow(int row)
    {
        if (Edit(row) is { } there)
            return there;
        Journal?.Place(this, row, null);
        if (row >= rows.Length)
            Array.Resize(ref rows, Math.Min(Grid.Rows, Math.Max(row + 1, Math.Max(16, rows.Length * 2))));
        if (row >= RowCount)
            RowCount = row + 1;
        return rows[row] = new OwnRow { Flags = HidesNew ? RowFlags.Hidden : RowFlags.None, Kept = Journal?.Stretch ?? 0 };
    }

    /// <summary>A cell to be read, a null reference (Unsafe.IsNullRef) where the sheet has none there.</summary>
    public ref readonly Cell Find(int row, int column) => ref Result(row, column);

    /// <summary>
    /// A cell to be given what is calculated: nobody keeps what it held, since it can be calculated again. A null
    /// reference where the sheet has none there.
    /// </summary>
    public ref Cell Result(int row, int column)
    {
        if (Row(row) is { } cells && cells.Find(column) is >= 0 and var index)
            return ref cells.Items[index];
        return ref Unsafe.NullRef<Cell>();
    }

    /// <summary>A cell to be changed, a null reference where the sheet has none there.</summary>
    public ref Cell Edit(int row, int column)
    {
        if (Row(row) is { } cells && cells.Find(column) is >= 0 and var index)
            return ref Edit(row)!.Items[index];
        return ref Unsafe.NullRef<Cell>();
    }

    public bool TryGet(int row, int column, out Cell cell)
    {
        ref readonly var found = ref Find(row, column);
        if (Unsafe.IsNullRef(in found))
        {
            cell = default;
            return false;
        }
        cell = found;
        return true;
    }

    /// <summary>A cell to be changed, made empty where the sheet has none there.</summary>
    public ref Cell Ensure(int row, int column) => ref EnsureRow(row).Ensure(column);

    public bool Remove(int row, int column)
    {
        if (Row(row) is not { } cells || cells.Find(column) is not (>= 0 and var index))
            return false;
        Edit(row)!.RemoveAt(index);
        return true;
    }

    /// <summary>Takes a row away that says nothing any more, and counts the rows anew.</summary>
    public void Drop(int row)
    {
        if ((uint)row >= (uint)RowCount)
            return;
        if (rows[row] != null)
            Journal?.Place(this, row, rows[row]);
        rows[row] = null;
        Settle();
    }

    /// <summary>
    /// The rectangle around all cells and all rows there are (a row without cells reaches as far as the cells of the
    /// others, or is one cell wide); null for a sheet without any.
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
            left = Math.Min(left, row.Items[0].Column);
            right = Math.Max(right, row.Items[row.Count - 1].Column);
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

    /// <summary>Puts a row, or none, at a place and gives back what stood there and how many rows there were: for the journal.</summary>
    internal (OwnRow? Row, int RowCount) Exchange(int at, OwnRow? row, int rowCount)
    {
        if (at >= rows.Length)
            Array.Resize(ref rows, at + 1);
        var had = (rows[at], RowCount);
        (rows[at], RowCount) = (row, rowCount);
        return had;
    }

    /// <summary>Exchanges the whole table of rows: for the journal.</summary>
    internal (OwnRow?[] Rows, int RowCount) Exchange(OwnRow?[] table, int rowCount)
    {
        var had = (rows, RowCount);
        (rows, RowCount) = (table, rowCount);
        return had;
    }
}
