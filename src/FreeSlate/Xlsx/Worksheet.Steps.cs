using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// Working a formula out step by step.
public sealed partial class Worksheet
{
    /// <summary>
    /// Begins to work a cell's formula out step by step, as Excel's command "Evaluate Formula" does: which part is
    /// worked out next and what the formula is with its value. A cell without a formula has come to its end at once.
    /// </summary>
    public FormulaEvaluation EvaluateSteps(int row, int column)
    {
        Check(row, column);
        return new FormulaEvaluation(this, row, column);
    }

    /// <inheritdoc cref="EvaluateSteps(int, int)"/>
    public FormulaEvaluation EvaluateSteps(string cell)
    {
        var place = CellRef.Parse(cell);
        return EvaluateSteps(place.Row, place.Column);
    }

    /// <summary>
    /// The formula a cell is calculated by with the cell it is written for, how it was entered and for which range;
    /// null for a cell without one, one of a data table, and one whose formula cannot be read.
    /// </summary>
    internal (ParsedFormula Parts, CellRef First, FormulaKind Kind, RangeRef? Range)? Calculated(int row, int column)
    {
        Load();
        var filling = Filling(row, column);
        if (filling is var (first, array, table))
        {
            if (table != null || array == null || array.Dynamic && (first.Row != row || first.Column != column))
                return null;
            (row, column) = (first.Row, first.Column);
        }
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula || FormulaText.Parts(formula) is not { } parts)
            return null;
        var entered = filling?.Array;
        return (parts, new CellRef(row, column), entered == null ? FormulaKind.Plain : entered.Dynamic ? FormulaKind.Dynamic : FormulaKind.Array, entered is { Dynamic: false } ? entered.Range : null);
    }
}
