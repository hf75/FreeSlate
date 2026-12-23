using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

public readonly partial record struct RangeRef
{
    /// <summary>
    /// The rectangle as Excel's Range.Address gives it: "$B$3:$D$7", "B$3", by numbers "R3C2:R7C4", "R[2]C[1]"; whole
    /// columns "$B:$D" or "C2:C4", whole rows "$3:$7" or "R3:R7", one of them "$3:$3" or "R3", the whole sheet as its rows.
    /// </summary>
    /// <param name="rowAbsolute">Whether rows are absolute; else, by numbers, they are counted from <paramref name="relativeTo"/>.</param>
    /// <param name="columnAbsolute">Whether columns are absolute.</param>
    /// <param name="relativeTo">The cell relative rows and columns are counted from by numbers, the sheet's first where it is left out: straight, not around the sheet's edge ("R[-27]C[-2]").</param>
    /// <param name="culture">The language whose letters name rows and columns by numbers (Excel's AddressLocal: Z3S2 in German); English where it is left out.</param>
    public string Address(bool rowAbsolute = true, bool columnAbsolute = true, ReferenceStyle style = ReferenceStyle.A1, CellRef relativeTo = default, Culture? culture = null)
    {
        var kind = IsWholeRows ? RefKind.Rows : IsWholeColumns ? RefKind.Columns : IsSingleCell ? RefKind.Cell : RefKind.Area;
        var (rows, columns) = (rowAbsolute || kind == RefKind.Columns, columnAbsolute || kind == RefKind.Rows);
        var node = new RefNode
        {
            Kind = kind, RowAbsolute1 = rows, RowAbsolute2 = rows, ColumnAbsolute1 = columns, ColumnAbsolute2 = columns,
            Row1 = rows ? Row : Row - relativeTo.Row, Row2 = rows ? LastRow : LastRow - relativeTo.Row,
            Column1 = columns ? Column : Column - relativeTo.Column, Column2 = columns ? LastColumn : LastColumn - relativeTo.Column,
        };
        return FormulaWriter.Show(new ParsedFormula(node, ""), relativeTo.Row, relativeTo.Column, culture ?? Culture.EnUS, null, style == ReferenceStyle.R1C1);
    }

    /// <summary>
    /// Reads the address of a rectangle in a notation: "B3:D7", or by numbers "R3C2:R7C4", "R[2]C", "C2:C4", "R5"; what
    /// a user types to go somewhere (Go To, the name box) where the workbook shows cells so.
    /// </summary>
    /// <param name="relativeTo">The cell relative rows and columns are counted from.</param>
    /// <param name="culture">The language whose letters name rows and columns by numbers; English where it is left out.</param>
    public static bool TryParse(string text, ReferenceStyle style, out RangeRef range, CellRef relativeTo = default, Culture? culture = null)
    {
        range = default;
        if (text == null || text.Length > 255)
            return false;
        if (style == ReferenceStyle.A1)
            return TryParse(text.AsSpan(), out range);
        if (text.StartsWith('=') || FormulaParser.TryParse(text, relativeTo.Row, relativeTo.Column, Syntax.Typed(culture ?? Culture.EnUS, true)) is not { Trailing: "", Root: RefNode { Sheet: null, Space: "" } reference })
            return false;
        range = reference.Resolve(relativeTo.Row, relativeTo.Column);
        return true;
    }
}
