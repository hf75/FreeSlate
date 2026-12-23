using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Calculates the formulas of some cells anew and no others: what they read elsewhere counts as it is (Excel's Range.Calculate, for workbooks that are
    /// not calculated after every change). What reads them follows with the next <see cref="Workbook.Recalculate"/>.
    /// </summary>
    public void Calculate(params ReadOnlySpan<RangeRef> ranges)
    {
        Load();
        var checkedRanges = new RangeRef[ranges.Length];
        for (var i = 0; i < ranges.Length; i++)
            checkedRanges[i] = Checked(ranges[i]);
        Workbook.Calculator.Calculate(this, checkedRanges);
        Renew(checkedRanges);
    }

    /// <inheritdoc cref="Calculate(ReadOnlySpan{RangeRef})"/>
    public void Calculate(string range) => Calculate(RangeRef.Parse(range));

    /// <summary>The next calculation is to calculate the formulas of some cells, and what reads them, as if they had just been entered.</summary>
    internal void Renew(ReadOnlySpan<RangeRef> ranges)
    {
        // Cells that share a formula go on sharing one.
        var fresh = new Dictionary<Formula, Formula>(ReferenceEqualityComparer.Instance);
        foreach (var range in ranges)
        {
            for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
            {
                if (Cells.Row(r) is not { Count: > 0 } row)
                    continue;
                for (var i = 0; i < row.Count; i++)
                {
                    var (column, formula) = (row.Cells[i].Column, row.Cells[i].Formula);
                    if (formula == null || column < range.Column || column > range.LastColumn)
                        continue;
                    if (!fresh.TryGetValue(formula, out var copy))
                        fresh[formula] = copy = new Formula(formula.Text, formula.Row, formula.Column) { Parsed = formula.Parsed };
                    Cells.Edit(r, column).SetFormula(copy);
                }
            }
        }
    }
}
