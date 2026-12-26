using Kind = FreeSlate.Xlsx.Painting.PivotFrame.Kind;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>What a cell of a pivot table is.</summary>
enum PivotCellKind
{
    /// <summary>A value, those of totals too.</summary>
    Value,

    /// <summary>The label of an item.</summary>
    Item,

    /// <summary>The label of an item's automatic subtotal.</summary>
    Subtotal,

    /// <summary>The label of a grand total.</summary>
    GrandTotal,

    /// <summary>The name of a data field.</summary>
    DataField,

    /// <summary>The name of a field, with its button.</summary>
    Field,

    /// <summary>What a filter above the table shows.</summary>
    FilterItem,

    /// <summary>The label of an item's subtotal by a function of its own.</summary>
    CustomSubtotal,

    /// <summary>The name of the field the data fields stand in.</summary>
    ValuesField,

    /// <summary>An empty cell among the labels, or a blank line.</summary>
    Blank,
}

// What single cells of a pivot table are, for macros that ask for them. Measured with tables of one and of two data fields in all three forms, 190 cells.
sealed partial class PivotReport
{
    /// <summary>The data field whose value a cell shows, by its place among them; -1 for a cell that shows no value.</summary>
    public int DataField(CellRef cell)
    {
        if (ValueCells is not { } values || !values.Contains(cell))
            return -1;
        var (row, column) = (cell.Row - data.Row, cell.Column - data.Column);
        if (row >= rows.Lines.Length || column >= columns.Lines.Length)
            return -1;
        return rows.DataLevel >= 0 ? rows.Data(row) : columns.DataLevel >= 0 ? columns.Data(column) : 0;
    }

    /// <summary>The cell with the value of a data field for some items, each a field and the item's place, in their order; null where the table shows none.</summary>
    public CellRef? ValueOf(int dataField, IReadOnlyList<(int Field, int Item)> wanted)
    {
        if (ValueCells is not { } values)
            return null;
        for (var row = values.Row; row <= values.LastRow; row++)
        {
            for (var column = values.Column; column <= values.LastColumn; column++)
            {
                var cell = new CellRef(row, column);
                if (DataField(cell) == dataField && Items(cell) is { } items && items.Count == wanted.Count && items.Order().SequenceEqual(wanted))
                    return cell;
            }
        }
        return null;
    }

    /// <summary>What a cell of a pivot table is of it.</summary>
    /// <param name="Kind">What it is.</param>
    /// <param name="Field">The field whose item, name or filter it shows, by its place among the fields; -2 for the field of the values, -1 for none.</param>
    /// <param name="Item">The item, by its place among the field's items; -1 for none.</param>
    /// <param name="Data">The data field whose name, value or grand total it shows; -1 for none.</param>
    /// <param name="Rows">Whether it lies beside the values; not so above them.</param>
    public readonly record struct Told(PivotCellKind Kind, int Field, int Item, int Data, bool Rows);

    /// <summary>What a cell of the table or of its filters is; null for a cell beside them.</summary>
    public Told? Tell(CellRef cell)
    {
        foreach (var filter in table.FilterCells)
        {
            if (filter.Contains(cell))
            {
                var field = table.PageFields.FirstOrDefault(f => f.LabelRanges.Concat(f.DataRanges).Any(r => r.Row <= cell.Row && r.LastRow >= cell.Row && Math.Abs(r.Column - cell.Column) <= 1));
                return new Told(cell.Column == filter.Column ? PivotCellKind.Field : PivotCellKind.FilterItem, field?.Index ?? -1, -1, -1, false);
            }
        }
        if (!body.Contains(cell))
            return null;
        var (row, column) = (cell.Row - data.Row, cell.Column - data.Column);
        if (ValueCells is { } values && values.Contains(cell))
            return rows.Lines.ElementAtOrDefault(row).Kind == Kind.Blank ? new Told(PivotCellKind.Blank, -1, -1, -1, true) : new Told(PivotCellKind.Value, -1, -1, DataField(cell), true);
        var fields = definition.DataFields.Count;
        if (row >= 0 != column >= 0)
        {
            var side = row >= 0 ? rows : columns;
            var line = row >= 0 ? row : column;
            if ((uint)line < (uint)side.Lines.Length && Labels(side, line, cell) is { } label)
                return label;
        }
        // The names of the fields on both axes: their own, or one for all where they stand in one column.
        foreach (var axis in new[] { table.RowFields, table.ColumnFields })
        {
            foreach (var field in axis)
            {
                if (!field.IsValues && field.LabelRanges.Any(r => r.Contains(cell)))
                    return new Told(field.Form == PivotForm.Compact ? PivotCellKind.Blank : PivotCellKind.Field, field.Index, -1, -1, axis == table.RowFields);
            }
        }
        // The corner is of the one data field, or of the field several stand in.
        if (cell.Column < data.Column && cell.Row < data.Row)
        {
            if (fields == 1)
                return new Told(cell == body.First ? PivotCellKind.DataField : PivotCellKind.Blank, -1, -1, 0, false);
            if (fields > 1)
                return new Told(!table.Sheet[cell].IsEmpty && string.Equals(table.Sheet[cell].Text, table.ValuesField.Caption, StringComparison.OrdinalIgnoreCase) ? PivotCellKind.ValuesField : PivotCellKind.Blank, -2, -1, -1, false);
        }
        return new Told(PivotCellKind.Blank, -1, -1, -1, false);
    }

    /// <summary>The item of an outer field in whose column a cell of a subtotal's line stands; null for one in the column of the subtotal's own.</summary>
    Told? OuterOf(Side side, int line, int depth, CellRef cell)
    {
        for (var level = 0; level < depth; level++)
        {
            if (side.Fields[level] >= 0 && Label(side, level, line, line, wide: false) is var at && at.Contains(cell) && at != Label(side, depth, line, line, wide: false))
                return new Told(PivotCellKind.Item, side.Fields[level], side.Paths[line][level], -1, true);
        }
        return null;
    }

    /// <summary>What a cell among the labels of a line shows; null for one above them, in the row of the fields' names.</summary>
    Told? Labels(Side side, int line, CellRef cell)
    {
        var (own, path) = (side.Lines[line], side.Paths[line]);
        if (!side.Rows && cell.Row < frame.LabelRow(0))
            return null;
        switch (own.Kind)
        {
            case Kind.Blank:
                return new Told(PivotCellKind.Blank, -1, -1, -1, side.Rows);
            case Kind.Grand:
                return new Told(PivotCellKind.GrandTotal, -1, -1, definition.DataFields.Count == 0 ? -1 : side.DataLevel >= 0 ? Math.Max(0, own.Data) : 0, side.Rows);
            // Beside the names of outer items, which stand once, the cells are of these (measured).
            case Kind.Subtotal when side.Rows && side.Depth(line) is > 0 and var depth && OuterOf(side, line, depth, cell) is { } around:
                return around;
            case Kind.Subtotal when side.Depth(line) is >= 0 and var outer:
                return new Told(own.Function == null ? PivotCellKind.Subtotal : PivotCellKind.CustomSubtotal, side.Fields[outer], path[outer], -1, side.Rows);
        }
        for (var level = path.Length - 1; level >= 0; level--)
        {
            if (path[level] < 0 || !Label(side, level, line, line, wide: false).Contains(cell))
                continue;
            return side.Fields[level] == -2 ? new Told(PivotCellKind.DataField, -1, -1, path[level], side.Rows) : new Told(PivotCellKind.Item, side.Fields[level], path[level], -1, side.Rows);
        }
        return new Told(PivotCellKind.Blank, -1, -1, -1, side.Rows);
    }
}
