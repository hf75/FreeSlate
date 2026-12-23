using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// Cells named by numbers in a formula being typed: R1C1, R[1]C[-1], in German Z1S1, Z(1)S(-1).
public sealed partial class FormulaDraft
{
    /// <summary>
    /// The cells named by numbers at a place, two joined by a colon as one, and the place behind them; null where none
    /// are named, which half a formula often is (=R[1 is no reference yet).
    /// </summary>
    RefNode? Numbers(int start, out int end)
    {
        end = start;
        if (FormulaParser.NumbersAt(Text, ref end, row, column, culture) is not { } first)
            return null;
        if (first.Kind != RefKind.Cell || end >= Text.Length || Text[end] != ':')
            return first;
        var next = end + 1;
        if (FormulaParser.NumbersAt(Text, ref next, row, column, culture) is not { Kind: RefKind.Cell } last || next < Text.Length && Text[next] == '#')
            return first;
        end = next;
        return new RefNode
        {
            Kind = RefKind.Area, Row1 = first.Row1, Column1 = first.Column1, RowAbsolute1 = first.RowAbsolute1, ColumnAbsolute1 = first.ColumnAbsolute1,
            Row2 = last.Row1, Column2 = last.Column1, RowAbsolute2 = last.RowAbsolute1, ColumnAbsolute2 = last.ColumnAbsolute1,
        };
    }

    /// <summary>
    /// The next of the four ways of a reference by numbers, in the order of the dollar signs in A1: RC[1] (counted from
    /// the formula's cell), R30C5, R30C[1], RC5. In which way Excel's F4 goes round here is taken from A1, not measured:
    /// a key pressed while a cell is edited cannot be sent to a hidden Excel.
    /// </summary>
    string? Cycled(int start)
    {
        if (Numbers(start, out _) is not { } cells)
            return null;
        // Whole columns and whole rows have one coordinate to fix.
        var (rows, columns) = (cells.Kind != RefKind.Columns, cells.Kind != RefKind.Rows);
        var (rowFixed, columnFixed) = (cells.RowAbsolute1, cells.ColumnAbsolute1);
        (rowFixed, columnFixed) = rows && columns
            ? (rowFixed, columnFixed) switch { (false, false) => (true, true), (true, true) => (true, false), (true, false) => (false, true), _ => (false, false) }
            : (!rowFixed, !columnFixed);
        return FormulaWriter.Show(Notation.Fixed(new ParsedFormula(cells, ""), rowFixed, columnFixed, row, column), row, column, culture, null, true);
    }
}
