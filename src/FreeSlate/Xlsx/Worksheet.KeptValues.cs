using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>Puts what a formula gave in its place: one value, or those of all the cells an array fills.</summary>
    internal void KeepValue(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula == null)
            return;
        var range = (cell.Flags & CellFlags.ArrayAnchor) != 0 && Arrays.TryGetValue(Grid.Key(row, column), out var array) ? array.Range : new RangeRef(row, column, row, column);
        var values = new List<(int Row, int Column, CellValue Value)>();
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { } line)
                continue;
            for (var i = 0; i < line.Count; i++)
            {
                if (range.Contains(r, line.Cells[i].Column) && (r != row || line.Cells[i].Column != column))
                    values.Add((r, line.Cells[i].Column, this[r, line.Cells[i].Column]));
            }
        }
        // The formula's own cell ends the array.
        PutValue(row, column, this[row, column]);
        foreach (var (r, c, value) in values)
            PutValue(r, c, value);
    }
}
