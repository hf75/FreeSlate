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

// What single cells of a pivot table are, for macros that ask for them.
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

    /// <summary>What a cell of the table or of its filters is; null for a cell beside them.</summary>
    public PivotCellKind? KindOf(CellRef cell)
    {
        foreach (var filter in table.FilterCells)
        {
            if (filter.Contains(cell))
                return cell.Column == filter.Column ? PivotCellKind.Field : PivotCellKind.FilterItem;
        }
        if (!body.Contains(cell))
            return null;
        if (ValueCells is { } values && values.Contains(cell))
            return rows.Lines.ElementAtOrDefault(cell.Row - data.Row).Kind == Kind.Blank ? PivotCellKind.Blank : PivotCellKind.Value;
        var side = cell.Row >= data.Row && cell.Column < data.Column ? rows : cell.Column >= data.Column && cell.Row < data.Row ? columns : null;
        var line = side == rows ? cell.Row - data.Row : cell.Column - data.Column;
        var isEmpty = table.Sheet[cell].Kind == ValueKind.Empty;
        if (table.DataFields.Any(d => d.LabelRanges.Any(r => r.Contains(cell))) && !isEmpty && (side == null || side.Lines.ElementAtOrDefault(line).Kind == Kind.Data))
            return PivotCellKind.DataField;
        if (side != null && (uint)line < (uint)side.Lines.Length && Label(cell) is not null | side.Lines[line].Kind != Kind.Data && !isEmpty)
        {
            return side.Lines[line] switch
            {
                { Kind: Kind.Grand } => PivotCellKind.GrandTotal,
                { Kind: Kind.Subtotal, Function: not null } => PivotCellKind.CustomSubtotal,
                { Kind: Kind.Subtotal } => PivotCellKind.Subtotal,
                { Kind: Kind.Blank } => PivotCellKind.Blank,
                _ => PivotCellKind.Item,
            };
        }
        if (isEmpty)
            return PivotCellKind.Blank;
        return table.ValuesField is { } all && table.DataFields.Count > 1 && string.Equals(table.Sheet[cell].Text, all.Caption, StringComparison.OrdinalIgnoreCase) ? PivotCellKind.ValuesField : PivotCellKind.Field;
    }
}
