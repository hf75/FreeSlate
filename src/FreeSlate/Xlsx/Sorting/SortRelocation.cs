using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// A formula a sort moves to another cell, as Excel writes it there (measured, tests/corpus/xlsx/questions/sort/05
/// and 12): a reference without a sheet is written as a copy writes it, its relative coordinates keeping their
/// distance from the cell (=A4*2 moved from row 4 to row 1 is =A1*2, =A3+A4 is =#REF!+A1 where the distance leads off
/// the sheet), its absolute ones staying; a reference that names a sheet keeps naming the cells it named (=Other!A4
/// moved to row 1 stays =Other!A4), and so does one that names the formula's own sheet. Names and references into
/// tables stay as they are written.
/// </summary>
sealed class SortRelocation : NodeRewriter
{
    int fromRow, fromColumn, toRow, toColumn;

    /// <summary>The formula for the other cell; null where it reads there as written.</summary>
    public ParsedFormula? At(ParsedFormula formula, int row, int column, int newRow, int newColumn)
    {
        (fromRow, fromColumn, toRow, toColumn) = (row, column, newRow, newColumn);
        var root = Visit(formula.Root);
        return ReferenceEquals(root, formula.Root) ? null : new ParsedFormula(root, formula.Trailing);
    }

    protected override Node Reference(RefNode node)
    {
        if (node.Sheet != null)
        {
            // The same cells from the new place: each relative coordinate counts the distance anew.
            var (rows, columns) = (fromRow - toRow, fromColumn - toColumn);
            if (rows == 0 && columns == 0)
                return node;
            var kept = new RefNode
            {
                Space = node.Space, Sheet = node.Sheet, Kind = node.Kind,
                Row1 = Shifted(node.Row1, node.RowAbsolute1 || node.Kind == RefKind.Columns, rows, Grid.Rows),
                Row2 = Shifted(node.Row2, node.RowAbsolute2 || node.Kind == RefKind.Columns, rows, Grid.Rows),
                Column1 = Shifted(node.Column1, node.ColumnAbsolute1 || node.Kind == RefKind.Rows, columns, Grid.Columns),
                Column2 = Shifted(node.Column2, node.ColumnAbsolute2 || node.Kind == RefKind.Rows, columns, Grid.Columns),
                RowAbsolute1 = node.RowAbsolute1, RowAbsolute2 = node.RowAbsolute2,
                ColumnAbsolute1 = node.ColumnAbsolute1, ColumnAbsolute2 = node.ColumnAbsolute2,
            };
            return kept;
        }
        var off = node.Kind switch
        {
            RefKind.Columns => Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns) || Off(node.Column2, node.ColumnAbsolute2, fromColumn, toColumn, Grid.Columns),
            RefKind.Rows => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Row2, node.RowAbsolute2, fromRow, toRow, Grid.Rows),
            RefKind.Cell => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns),
            _ => Off(node.Row1, node.RowAbsolute1, fromRow, toRow, Grid.Rows) || Off(node.Row2, node.RowAbsolute2, fromRow, toRow, Grid.Rows)
                 || Off(node.Column1, node.ColumnAbsolute1, fromColumn, toColumn, Grid.Columns) || Off(node.Column2, node.ColumnAbsolute2, fromColumn, toColumn, Grid.Columns),
        };
        return off ? new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space } : node;
    }

    /// <summary>A stored coordinate that names the same line from a cell <paramref name="by"/> lines further on.</summary>
    static int Shifted(int stored, bool absolute, int by, int size) => absolute ? stored : (stored + by) & (size - 1);

    /// <summary>Whether a relative coordinate leaves the sheet once its formula is written for the other cell.</summary>
    static bool Off(int stored, bool absolute, int from, int to, int size)
    {
        if (absolute)
            return false;
        var at = RefNode.At(stored, false, from, size) - from + to;
        return at < 0 || at >= size;
    }
}
