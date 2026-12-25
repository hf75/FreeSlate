using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Formulas that lead back to themselves where iterative calculation is off.
sealed partial class Calculator
{
    /// <summary>The formulas of circles that keep their value, and those that show 0 for reading one; null except while <see cref="Once"/> works.</summary>
    HashSet<(Worksheet Sheet, long Key)>? keeping;

    /// <summary>The formulas a circle came back to: the value they were read with stays.</summary>
    readonly HashSet<(Worksheet Sheet, long Key)> closing = [];

    /// <summary>The formulas that held no value when the calculation began, by sheet in the order of the cells; null where none can have been given a wrong one since.</summary>
    Dictionary<Worksheet, List<long>>? bare;

    /// <summary>
    /// The formulas that lead back to themselves, and those that read them, with iterative calculation off. Those that hold a value keep it, whatever
    /// changes (measured: Excel's keep theirs in every calculation until the circle is broken), and a new formula that reads one of them shows 0, as one
    /// does that is entered beside a circle or closes it. Where none holds a value yet, as in a workbook a program wrote, each is calculated once, row by
    /// row from the first sheet on: the formula the circle comes back to is read as 0, and shows it (as in files whose circles Excel calculated from
    /// nothing).
    /// </summary>
    void Once(HashSet<(Worksheet Sheet, long Key)> found)
    {
        var order = new List<(Worksheet Sheet, int Row, int Column)>(found.Count);
        foreach (var (sheet, key) in found)
            order.Add((sheet, (int)(key >> 14), (int)(key & (Grid.Columns - 1))));
        order.Sort(static (a, b) => a.Sheet != b.Sheet ? a.Sheet.Index.CompareTo(b.Sheet.Index) : a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column.CompareTo(b.Column));
        keeping = [];
        closing.Clear();
        foreach (var (sheet, row, column) in order)
        {
            if (IsNew(sheet, row, column))
                Bare(sheet, row, column);
            else
                keeping.Add((sheet, Grid.Key(row, column)));
        }
        var first = moved.Count;
        sweeping = true;
        try
        {
            foreach (var (sheet, row, column) in order)
            {
                if (!keeping.Contains((sheet, Grid.Key(row, column))))
                    Settle(sheet, row, column);
            }
            // A dynamic array fills cells that were empty when some of the others read them: those are calculated again,
            // the array itself is not (measured: A1 with =B2+2 beside B1 with =SEQUENCE(A1) comes to 4, B1 to two cells).
            for (var at = first; part == null && at < moved.Count && at < first + MostSpills; at++)
                Again(moved[at].Sheet, moved[at].Range);
        }
        finally
        {
            (sweeping, touched, keeping) = (false, false, null);
            foreach (var (sheet, row, column) in order)
                Flag(sheet, row, column, dirty: false);
        }
    }

    /// <summary>How many times dynamic arrays in circles may fill other cells before they are left as they are.</summary>
    const int MostSpills = 64;

    /// <summary>Calculates the formulas once more that read the cells a dynamic array came to fill, and what reads those.</summary>
    void Again(Worksheet sheet, RangeRef range)
    {
        var index = dependencies ??= new Dependencies(this);
        var from = waiting.Count;
        run++;
        work = 0;
        queue.Clear();
        // Marked already, the array is passed over.
        Flag(sheet, range.Row, range.Column, dirty: true);
        queue.Add((index.Of(sheet), range));
        Spread();
        Flag(sheet, range.Row, range.Column, dirty: false);
        var again = waiting.GetRange(from, waiting.Count - from);
        waiting.RemoveRange(from, waiting.Count - from);
        foreach (var (at, row, column) in again)
            Settle(at, row, column);
    }

    /// <summary>Whether a formula held no value when the calculation began.</summary>
    bool IsNew(Worksheet sheet, int row, int column) =>
        IsVacant(sheet, row, column) || bare != null && bare.TryGetValue(sheet, out var keys) && keys.BinarySearch(Grid.Key(row, column)) >= 0;

    /// <summary>A formula without a value: whatever an earlier round of this calculation gave it goes, and a dynamic array fills no cells yet.</summary>
    void Bare(Worksheet sheet, int row, int column)
    {
        ref var cell = ref sheet.Cells.Result(row, column);
        if (Unsafe.IsNullRef(in cell))
            return;
        if (cell.Kind != ValueKind.Empty)
        {
            cell.SetValue(CellValue.Empty);
            sheet.Touch();
        }
        if ((cell.Flags & CellFlags.ArrayAnchor) != 0 && sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array) && array.Dynamic && !array.Range.IsSingleCell)
            Move(sheet, row, column, array, new RangeRef(row, column, row, column));
    }

    /// <summary>
    /// The formulas without a value as a calculation begins, in workbooks with dynamic arrays: only there may one be calculated from
    /// cells an array fills later, and hold a wrong value when its circle comes to light.
    /// </summary>
    void Remember()
    {
        bare = null;
        if (Book.Iterate || !Book.Sheets.Any(s => s.HasCells && s.Arrays.Values.Any(a => a.Dynamic)))
            return;
        foreach (var sheet in Book.Sheets)
        {
            if (!sheet.HasCells)
                continue;
            List<long>? keys = null;
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    if (cell.HasFormula && cell.Kind == ValueKind.Empty)
                        (keys ??= []).Add(Grid.Key(r, cell.Column));
                }
            }
            if (keys != null)
                (bare ??= []).Add(sheet, keys);
        }
    }

    /// <summary>
    /// A formula of a circle whose value stands whatever it came to: the one it was read with where the circle came back to it, 0 where it is new and
    /// reads one that keeps its value. True where what reads it has to know that.
    /// </summary>
    bool Stays(Worksheet sheet, int row, int column)
    {
        var closed = closing.Contains((sheet, Grid.Key(row, column)));
        if (!touched)
            return false;
        keeping!.Add((sheet, Grid.Key(row, column)));
        if (!closed && IsVacant(sheet, row, column))
            Store(sheet, row, column, Value.Of(0));
        return true;
    }
}
