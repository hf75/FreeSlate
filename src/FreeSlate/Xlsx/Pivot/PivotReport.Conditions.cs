using Reference = FreeSlate.Xlsx.Pivot.PivotArea.Reference;

namespace FreeSlate.Xlsx.Pivot;

// The parts of a pivot table as its conditional formats name them: always values, with the data field they are of
// (measured with tests/corpus/xlsx/questions/make, p4).
sealed partial class PivotReport
{
    /// <summary>The cells of the table's values; null where it has none.</summary>
    public RangeRef? ValueCells => definition.DataFields.Count == 0 || data.Rows <= 0 || data.Columns <= 0 ? null : data;

    /// <summary>The parts of the table that cells of its values are; the items are named one by one, all of a field's too.</summary>
    public List<PivotArea> ConditionAreas(RangeRef range)
    {
        var parts = new List<PivotArea>();
        if (range.Intersect(data) is { } values)
            Values(parts, values, explicitly: true);
        return [.. parts.Select(p => Condition(p.References, p.GrandRow, p.GrandColumn, p.Outline, collapsed: true))];
    }

    /// <summary>All cells that show the values of the data field a cell shows, the totals too.</summary>
    public PivotArea ConditionData(CellRef cell) => new()
    {
        Outline = false, FieldPosition = 0, References = [new Reference { Field = -2, Items = [Math.Max(DataAt(cell), 0)], Selected = false }],
    };

    /// <summary>
    /// The cells that show the values of a cell's data field where the items of the two fields cross whose items the cell
    /// shows, without totals; from a total those of the first field of its axis.
    /// </summary>
    public PivotArea ConditionFields(CellRef cell)
    {
        var references = new List<Reference>();
        Add(rows, cell.Row - data.Row);
        Add(columns, cell.Column - data.Column);
        return new PivotArea { Outline = false, Collapsed = true, FieldPosition = 0, References = [new Reference { Field = -2, Items = [Math.Max(DataAt(cell), 0)], Selected = false }, .. references.OrderBy(r => r.Field)] };

        void Add(Side side, int line)
        {
            if ((uint)line >= (uint)side.Lines.Length)
                return;
            var level = side.Depth(line);
            if (level < 0)
                level = side.Fields.FindIndex(f => f != -2);
            if (level < 0)
                return;
            // In a report without heading lines an outer field's values stand in the lines of its totals.
            var total = side.Lines[line].Kind == Painting.PivotFrame.Kind.Subtotal && !(side.Rows && Outlined);
            references.Add(new Reference { Field = side.Fields[level], Selected = false, Automatic = total && side.Lines[line].Function == null, Functions = total && side.Lines[line].Function is { } function ? [function] : [] });
        }
    }

    /// <summary>
    /// The values that belong together where a rule takes the items of the rows, or those of the columns, by themselves:
    /// those of the items below one of the next outer field, in one column or one row (p4, "the top of inner items for
    /// rows": F6, G7, B9, E9 and C10, one for each column of the first region).
    /// </summary>
    public ConditionGroups Groups(IReadOnlyList<PivotArea> areas, bool byRows)
    {
        var side = byRows ? rows : columns;
        var level = areas.SelectMany(a => a.References).Select(r => side.Fields.IndexOf(r.Field)).DefaultIfEmpty(-1).Max();
        var (first, last) = (new int[side.Lines.Length], new int[side.Lines.Length]);
        for (var i = 0; i < first.Length; i++)
        {
            var same = i > 0 && (level <= 0 || side.Paths[i].Length >= level && side.Paths[i - 1].Length >= level && side.Paths[i].AsSpan(0, level).SequenceEqual(side.Paths[i - 1].AsSpan(0, level)));
            first[i] = same ? first[i - 1] : i;
        }
        for (var i = last.Length - 1; i >= 0; i--)
            last[i] = i + 1 < last.Length && first[i + 1] == first[i] ? last[i + 1] : i;
        return new ConditionGroups(data, first, last, byRows);
    }

    /// <summary>The data field a cell of the values shows; -1 for one that shows none.</summary>
    internal int DataAt(CellRef cell)
    {
        var (row, column) = (cell.Row - data.Row, cell.Column - data.Column);
        if (definition.DataFields.Count == 0 || (uint)row >= (uint)rows.Lines.Length || (uint)column >= (uint)columns.Lines.Length)
            return -1;
        return rows.DataLevel >= 0 ? rows.Data(row) : columns.DataLevel >= 0 ? columns.Data(column) : 0;
    }

    /// <summary>A part of the values in the words of a conditional format: the one data field is named where it stands on neither axis.</summary>
    PivotArea Condition(IReadOnlyList<Reference> references, bool grandRow, bool grandColumn, bool outline, bool collapsed) => new()
    {
        Type = PivotArea.Kind.Data, GrandRow = grandRow, GrandColumn = grandColumn, Outline = outline, Collapsed = collapsed, FieldPosition = 0,
        References = references.Any(r => r.Field == -2) || rows.DataLevel >= 0 || columns.DataLevel >= 0 ? references : [new Reference { Field = -2, Items = [0], Selected = false }, .. references],
    };
}

/// <summary>Which values of a pivot table a rule takes together that compares the items of the rows, or of the columns, by themselves.</summary>
sealed class ConditionGroups(RangeRef data, int[] first, int[] last, bool byRows)
{
    /// <summary>The cells a cell is compared with, those between that the rule is not for included.</summary>
    public RangeRef Of(int row, int column)
    {
        var line = byRows ? row - data.Row : column - data.Column;
        if (!data.Contains(row, column) || (uint)line >= (uint)first.Length)
            return new RangeRef(row, column, row, column);
        return byRows ? new RangeRef(data.Row + first[line], column, data.Row + last[line], column) : new RangeRef(row, data.Column + first[line], row, data.Column + last[line]);
    }
}
