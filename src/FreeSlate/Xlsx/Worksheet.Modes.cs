using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx;

// Calculating a sheet or a range alone, and with the numbers its cells show.
public sealed partial class Worksheet
{
    /// <summary>
    /// Calculates the formulas of the sheet that wait, for a workbook calculated by hand (Excel's "Calculate Sheet"), and its
    /// data tables, for one calculated but for these. What they read of other sheets is read as it stands, also where that
    /// waits itself; and it stays so while a table tries its values.
    /// </summary>
    public void Calculate()
    {
        if (!HasCells)
            return;
        Load();
        Workbook.Calculator.Calculate(this, null);
    }

    /// <summary>
    /// Calculates every formula of a range, whether it waits or not, in the order they need among themselves. What they
    /// read outside the range is read as it stands. A data table's cells keep their values.
    /// </summary>
    public void Calculate(RangeRef range)
    {
        Load();
        Workbook.Calculator.Calculate(this, range);
    }

    public void Calculate(string range) => Calculate(RangeRef.Parse(range));

    /// <summary>Lets the formulas of a range, and all that read its cells, wait to be calculated, as if something they read had changed (Excel's Range.Dirty).</summary>
    public void MarkForCalculation(RangeRef range)
    {
        Load();
        Workbook.Calculator.Demand(this, range);
    }

    public void MarkForCalculation(string range) => MarkForCalculation(RangeRef.Parse(range));

    /// <summary>
    /// Rounds the numbers of cells that were given another value or another format to what they show, where the
    /// workbook calculates with that. A formula's result is rounded when it is calculated next: 1/3 stays what it is
    /// in a cell that gets one decimal while the workbook is calculated by hand (measured). Only when the workbook starts
    /// to calculate so, the results it has are rounded with the rest.
    /// </summary>
    internal void Round(RangeRef range, bool results = false)
    {
        if (!Workbook.PrecisionAsDisplayed)
            return;
        Load();
        var formulas = false;
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                var formula = (cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0;
                formulas |= formula;
                if (formula && !results || cell.Kind != ValueKind.Number || Rounded(cell.Number, cell.Style) is var number && number.Equals(cell.Number))
                    continue;
                Cells.Edit(r, cell.Column).Number = number;
                row = Cells.Row(r)!;
            }
        }
        if (formulas)
            Workbook.Edited();
    }

    internal void Round(int row, int column) => Round(new RangeRef(row, column, row, column));

    /// <summary>A number as a cell of a format holds it in a workbook that calculates with what cells show.</summary>
    internal double Rounded(double number, int style) => ShownPrecision.Of(number, Workbook.Styles.CellFormat(style).NumberFormat(Workbook.Culture));
}
