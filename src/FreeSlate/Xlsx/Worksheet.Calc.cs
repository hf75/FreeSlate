using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Gives a cell a formula the way today's Excel takes one typed into a cell: nothing in it is cut to one value,
    /// and a result of several values fills the cells below and beside (it spills). <see cref="SetFormula(int, int, string)"/>
    /// gives a formula of the older kind, where a range standing for one value means the cell in the formula's own
    /// row or column.
    /// </summary>
    public void SetDynamicFormula(int row, int column, string formula)
    {
        SetFormula(row, column, formula);
        ref var cell = ref Cells.Find(row, column);
        cell.Flags |= CellFlags.ArrayAnchor;
        Arrays[Grid.Key(row, column)] = new ArrayFormula { Range = new RangeRef(row, column, row, column), Dynamic = true };
    }

    public void SetDynamicFormula(string cell, string formula)
    {
        var place = CellRef.Parse(cell);
        SetDynamicFormula(place.Row, place.Column, formula);
    }

    /// <summary>
    /// Enters an array formula for a range (what Ctrl+Shift+Enter does): the formula is calculated on whole ranges and
    /// arrays, and its result is laid over the range: one value fills it, a single row or column repeats, cells the
    /// result does not reach show #N/A.
    /// </summary>
    public void SetArrayFormula(RangeRef range, string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        if (range.Count > 1 << 22)
            throw new ArgumentException("The range of an array formula is too large.", nameof(range));
        // What the cells held makes way.
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                ref var held = ref Cells.Ensure(r, c);
                Unlink(ref held, r, c);
                (held.Kind, held.Number, held.Item) = (ValueKind.Empty, 0, null);
                held.Flags |= CellFlags.ArrayPart;
            }
        }
        SetFormula(range.Row, range.Column, formula);
        ref var cell = ref Cells.Find(range.Row, range.Column);
        cell.Flags |= CellFlags.ArrayAnchor;
        Arrays[Grid.Key(range.Row, range.Column)] = new ArrayFormula { Range = range };
    }

    public void SetArrayFormula(string range, string formula) => SetArrayFormula(RangeRef.Parse(range), formula);

    /// <summary>Empties the cells an array formula filled, when its formula goes.</summary>
    void ClearFilled(RangeRef range, int row, int column)
    {
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { } cells)
                continue;
            var at = cells.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < cells.Count && cells.Cells[i].Column <= range.LastColumn; i++)
            {
                ref var filled = ref cells.Cells[i];
                if ((filled.Flags & CellFlags.ArrayPart) == 0 || r == row && filled.Column == column)
                    continue;
                filled.Flags &= ~CellFlags.ArrayPart;
                (filled.Kind, filled.Number, filled.Item) = (ValueKind.Empty, 0, null);
            }
        }
    }
}
