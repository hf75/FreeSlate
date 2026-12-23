namespace FreeSlate.Xlsx.Pivot;

// What single cells of a pivot table stand for.
sealed partial class PivotReport
{
    /// <summary>
    /// The items whose value a cell shows, each a field and the item's place among the field's; none for the grand total,
    /// null where the cell shows no value (a label, an empty line between items).
    /// </summary>
    public List<(int Field, int Item)>? Items(CellRef cell)
    {
        if (ValueCells is not { } values || !values.Contains(cell))
            return null;
        var items = new List<(int, int)>();
        return Add(rows, cell.Row - data.Row) && Add(columns, cell.Column - data.Column) ? items : null;

        bool Add(Side side, int line)
        {
            if ((uint)line >= (uint)side.Lines.Length || side.Lines[line].Kind == Painting.PivotFrame.Kind.Blank)
                return false;
            var path = side.Paths[line];
            for (var level = 0; level < path.Length; level++)
            {
                if (side.Fields[level] >= 0 && path[level] >= 0)
                    items.Add((side.Fields[level], path[level]));
            }
            return true;
        }
    }

    /// <summary>The item a label names, by its field and its place among the field's items; null for a cell that names none.</summary>
    public (int Field, int Item)? Label(CellRef cell)
    {
        foreach (var side in new[] { rows, columns })
        {
            var line = side.Rows ? cell.Row - data.Row : cell.Column - data.Column;
            if ((uint)line >= (uint)side.Lines.Length)
                continue;
            var path = side.Paths[line];
            for (var level = path.Length - 1; level >= 0; level--)
            {
                if (path[level] >= 0 && side.Fields[level] >= 0 && Label(side, level, line, line, wide: false).Contains(cell))
                    return (side.Fields[level], path[level]);
            }
        }
        return null;
    }
}
