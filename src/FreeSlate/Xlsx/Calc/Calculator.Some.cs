using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// Formulas that stand in no cell.
sealed partial class Calculator
{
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
}
