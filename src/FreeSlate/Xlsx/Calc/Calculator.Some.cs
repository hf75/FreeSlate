using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Calculating some cells and no others.
sealed partial class Calculator
{
    /// <summary>
    /// Calculates the formulas in some ranges of a sheet, each after those of them it reads. What they read elsewhere counts as it is, whether it is up to
    /// date or not.
    /// </summary>
    public void Calculate(Worksheet sheet, IReadOnlyList<RangeRef> ranges)
    {
        if (Frozen)
            return;
        Now = Book.Clock?.Invoke() ?? DateTime.Now;
        var journal = Book.Journal;
        journal?.Calculating = true;
        try
        {
            foreach (var (row, column) in Formulas(sheet, ranges))
                sheet.Cells.Result(row, column).Flags |= CellFlags.Dirty;
            foreach (var (row, column) in Formulas(sheet, ranges))
                Settle(sheet, row, column);
        }
        finally
        {
            moved.Clear();
            journal?.Calculating = false;
        }
    }

    /// <summary>What a formula of today gives as if it stood in a cell: cells as a reference to them, else values; null where the engine cannot calculate it.</summary>
    public Value? Refer(ParsedFormula formula, CellRef cell, Worksheet sheet)
    {
        Refresh();
        var mine = level;
        var evaluator = Take();
        evaluator.WantsCells = true;
        try
        {
            while (true)
            {
                try
                {
                    evaluator.Begin(sheet, cell.Row, cell.Column, FormulaKind.Dynamic, null);
                    var value = evaluator.Run(formula.Root);
                    return evaluator.Unavailable ? (Value?)null : value;
                }
                catch (TooDeepException deep)
                {
                    (level, depth) = (mine + 1, 0);
                    Settle(deep.Sheet, deep.Row, deep.Column);
                }
            }
        }
        finally
        {
            evaluator.WantsCells = false;
            level = mine;
        }
    }

    /// <summary>The cells in some ranges that have a formula, or are filled by one, row by row.</summary>
    static List<(int Row, int Column)> Formulas(Worksheet sheet, IReadOnlyList<RangeRef> ranges)
    {
        var cells = new List<(int, int)>();
        foreach (var range in ranges)
        {
            for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
            {
                if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0 && cell.Column >= range.Column && cell.Column <= range.LastColumn)
                        cells.Add((r, cell.Column));
                }
            }
        }
        return cells;
    }
}
