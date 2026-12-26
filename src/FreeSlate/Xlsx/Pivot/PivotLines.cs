using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>What a row or a column of a pivot table shows.</summary>
public enum PivotLineKind
{
    /// <summary>Items, or the names of data fields.</summary>
    Items,
    Subtotal,
    GrandTotal,

    /// <summary>The empty line behind the items of a field that has one (<see cref="PivotField.BlankLines"/>).</summary>
    Blank,
}

/// <summary>A row or a column of a pivot table's values: which items it is of. It tells how the table was laid out when it was asked for.</summary>
public sealed class PivotLine
{
    internal PivotLine(PivotTable table, bool isRow, int position, PivotLineKind kind, IReadOnlyList<CellRef> cells, IReadOnlyList<CellRef> allCells, int data, List<(int Field, int Item)> items) =>
        (Table, IsRow, Position, Kind, Cells, AllCells, Data, Named) = (table, isRow, position, kind, cells, allCells, data, items);

    public PivotTable Table { get; }

    /// <summary>Whether it is a row; else it is a column.</summary>
    public bool IsRow { get; }

    /// <summary>Its place among the rows or the columns of the values, counted from 1.</summary>
    public int Position { get; }

    public PivotLineKind Kind { get; }

    /// <summary>The cells of its labels: one for each field whose items stand in a column or row of their own.</summary>
    public IReadOnlyList<CellRef> Cells { get; }

    /// <summary>A cell for each field, though the items of all of them stand in one column (measured in Excel, which counts on into the values there).</summary>
    internal IReadOnlyList<CellRef> AllCells { get; }

    /// <summary>The place of the data field it shows, where the data fields stand on this axis; else -1.</summary>
    internal int Data { get; }

    internal List<(int Field, int Item)> Named { get; }

    /// <summary>The data field it shows; null where there is one alone, or the data fields stand on the other axis.</summary>
    public PivotDataField? DataField => Data >= 0 && Data < Table.DataFields.Count ? Table.DataFields[Data] : null;

    /// <summary>The items it is of, from the outermost field on; none for a grand total.</summary>
    public IReadOnlyList<PivotItem> Items => [.. Named.Select(n => Table.Fields[n.Field].Items.FirstOrDefault(i => i.Place == n.Item)).OfType<PivotItem>()];
}

sealed partial class PivotReport
{
    /// <summary>The rows or the columns of the values, as they lie now.</summary>
    public List<PivotLine> LinesOf(bool isRows)
    {
        var side = isRows ? rows : columns;
        var made = new List<PivotLine>();
        for (var line = 0; line < side.Lines.Length; line++)
        {
            var (own, path) = (side.Lines[line], side.Paths[line]);
            var kind = own.Kind switch { PivotFrame.Kind.Subtotal => PivotLineKind.Subtotal, PivotFrame.Kind.Grand => PivotLineKind.GrandTotal, PivotFrame.Kind.Blank => PivotLineKind.Blank, _ => PivotLineKind.Items };
            var levels = side.Fields.Count == 0 ? 0 : kind switch { PivotLineKind.Items => path.Length, PivotLineKind.Subtotal => Math.Max(1, side.Depth(line) + 1), _ => 1 };
            var (cells, all) = (new List<CellRef>(), new List<CellRef>());
            for (var level = 0; level < levels; level++)
            {
                var label = Label(side, level, line, line, wide: false).First;
                if (!cells.Contains(label))
                    cells.Add(label);
                all.Add(isRows ? new CellRef(label.Row, body.Column + level) : label);
            }
            // The subtotals and the lines behind of a compact form stand in the one column of the labels.
            if (kind != PivotLineKind.Items)
                all = [.. cells];
            var items = new List<(int, int)>();
            for (var level = 0; level < path.Length && (kind != PivotLineKind.Subtotal || level < levels); level++)
            {
                if (side.Fields[level] != -2 && path[level] >= 0)
                    items.Add((side.Fields[level], path[level]));
            }
            made.Add(new PivotLine(table, isRows, line + 1, kind, cells, all, side.DataLevel >= 0 ? side.Data(line) : -1, items));
        }
        return made;
    }

    /// <summary>The line on an axis a cell belongs to, counted from 1; 0 for a cell of the table in none of them, null for one that is not asked for its line on that axis (measured in Excel).</summary>
    public int? LineAt(CellRef cell, bool isRows)
    {
        if (!body.Contains(cell))
            return null;
        var (row, column) = (cell.Row - data.Row, cell.Column - data.Column);
        var (side, line) = isRows ? (rows, row) : (columns, column);
        // The name of the one data field, in the corner, is of no line.
        if (cell == body.First && row < 0 && column < 0 && definition.DataFields.Count == 1)
            return null;
        // The values are of the lines of the axis the data fields stand on.
        if (row >= 0 && column >= 0)
            return side.DataLevel < 0 ? null : side.Data(line) >= 0 ? line + 1 : 0;
        if (isRows ? column >= 0 : row >= 0 || column < 0)
            return null;
        return isRows ? row < 0 ? 0 : row < side.Lines.Length ? line + 1 : null : cell.Row < frame.LabelRow(0) ? 0 : line < side.Lines.Length ? line + 1 : null;
    }

    /// <summary>The function of a subtotal of its own a cell is the label of; null for every other cell.</summary>
    public PivotFunction? FunctionAt(CellRef cell)
    {
        var (row, column) = (cell.Row - data.Row, cell.Column - data.Column);
        return Tell(cell) is { Kind: PivotCellKind.CustomSubtotal, Rows: var isRow } ? (isRow ? rows.Lines[row] : columns.Lines[column]).Function : null;
    }
}

public sealed partial class PivotTable
{
    /// <summary>The rows of the values from above to below: which items each is of, and which are totals.</summary>
    public IReadOnlyList<PivotLine> RowLines => new PivotReport(this).LinesOf(true);

    /// <summary>The columns of the values from left to right.</summary>
    public IReadOnlyList<PivotLine> ColumnLines => new PivotReport(this).LinesOf(false);
}

public sealed partial class PivotField
{
    /// <summary>The column (of a field on the rows) or the row whose values order the items; the grand total's where nothing else was said, null where the items keep their own order.</summary>
    public PivotLine? SortedByLine
    {
        get
        {
            if (SortedBy is not { } by || Orientation is not (PivotAxis.Row or PivotAxis.Column))
                return null;
            var lines = Orientation == PivotAxis.Row ? Table.ColumnLines : Table.RowLines;
            var items = Definition!.SortItems;
            return lines.FirstOrDefault(l => (l.Data < 0 || l.Data == by.Index) && l.Named.Count == items.Count && l.Named.All(items.Contains) && (items.Count > 0 || l.Kind != PivotLineKind.Blank));
        }
    }

    /// <summary>Keeps the field's items in the order of a data field's values in one column of the table (one row, for a field on the columns).</summary>
    /// <param name="order">The direction.</param>
    /// <param name="by">The data field.</param>
    /// <param name="line">One of <see cref="PivotTable.ColumnLines"/> for a field on the rows, of <see cref="PivotTable.RowLines"/> for one on the columns.</param>
    /// <exception cref="ArgumentException">The line is of the field's own axis, or of another table.</exception>
    public void Sort(PivotSortOrder order, PivotDataField by, PivotLine line)
    {
        ArgumentNullException.ThrowIfNull(by);
        ArgumentNullException.ThrowIfNull(line);
        if (IsValues || Table.IsOnModel)
            throw new InvalidOperationException("Only a field of a table on cells can be sorted by one line of the values.");
        if (line.Table != Table || line.IsRow == (Orientation == PivotAxis.Row) || Orientation is not (PivotAxis.Row or PivotAxis.Column))
            throw new ArgumentException("The items on rows are sorted by a column, those on columns by a row.", nameof(line));
        Table.Change(() => Table.Sorted(Index, order, by.Index, line.Named));
    }
}

public sealed partial class PivotItem
{
    /// <summary>The group the item was put into, an item of the field that shows the groups; null for an item in none.</summary>
    public PivotItem? Group
    {
        get
        {
            var table = Field.Table;
            if (Field.CacheField?.Group is not { ParentField: >= 0 and var outer } || outer == Field.Index || outer >= table.Fields.Count || table.Fields[outer].CacheField?.Group is not { } groups)
                return null;
            var at = groups.BaseField == Field.Index && (uint)CacheIndex < (uint)groups.Discrete.Length ? groups.Discrete[CacheIndex] : -1;
            // An item in no group stands among the groups by itself.
            return at < 0 || groups.Discrete.Count(g => g == at) < 2 ? null : table.Fields[outer].Items.FirstOrDefault(i => i.CacheIndex == at);
        }
    }

    /// <summary>The items that were put into this group; none for an item that is no group.</summary>
    public IReadOnlyList<PivotItem> Members
    {
        get
        {
            if (Field.CacheField?.Group is not { Discrete.Length: > 0 } groups || groups.BaseField == Field.Index)
                return [];
            var own = CacheIndex;
            List<PivotItem> members = [.. Field.Table.Fields[groups.BaseField].Items.Where(i => (uint)i.CacheIndex < (uint)groups.Discrete.Length && groups.Discrete[i.CacheIndex] == own)];
            return members.Count > 1 ? members : [];
        }
    }
}
