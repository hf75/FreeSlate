using System.Text;

namespace FreeSlate.Xlsx.Formulas;

static partial class FormulaWriter
{
    /// <summary>A corner of a reference on the sheet, each coordinate the row or column itself or one counted from the formula's cell.</summary>
    readonly record struct Corner(int Row, bool RowAbsolute, int Column, bool ColumnAbsolute);

    /// <summary>
    /// A reference by numbers, in the letters and brackets of a culture: the row and column themselves where they are
    /// absolute, else how far they lie from the formula's cell, in brackets, and nothing where that is its own row or
    /// column (R1C1, R[1]C[-1], RC). One that went around the sheet's edge is counted the straight way (measured:
    /// RC[-4] in column D is column XFD and shown as RC[16380]). One whole row or column is written once: R1, C[2].
    /// </summary>
    static void ByNumbers(StringBuilder text, RefKind kind, Corner first, Corner last, int row, int column, Culture letters)
    {
        var (rows, columns) = (kind != RefKind.Columns, kind != RefKind.Rows);
        Write(first);
        if (kind == RefKind.Area || kind == RefKind.Rows && (first.Row, first.RowAbsolute) != (last.Row, last.RowAbsolute)
            || kind == RefKind.Columns && (first.Column, first.ColumnAbsolute) != (last.Column, last.ColumnAbsolute))
        {
            text.Append(':');
            Write(last);
        }

        void Write(Corner corner)
        {
            if (rows)
                Line(letters.RowLetter, corner.Row, corner.RowAbsolute, row);
            if (columns)
                Line(letters.ColumnLetter, corner.Column, corner.ColumnAbsolute, column);
        }

        void Line(char letter, int place, bool absolute, int own)
        {
            text.Append(letter);
            if (absolute)
                text.Append(place + 1);
            else if (place != own)
                text.Append(letters.OffsetOpen).Append(place - own).Append(letters.OffsetClose);
        }
    }

    /// <summary>
    /// The name of a formula typed by numbers that reads as a cell in A1, or one that is a logical value in English,
    /// without the prefix files write before it (_xlnm.A1, _xlnm.TRUE); null for any other.
    /// </summary>
    internal static string? CellName(string name) =>
        name.StartsWith(FormulaParser.CellPrefix, StringComparison.OrdinalIgnoreCase)
        && name.AsSpan(FormulaParser.CellPrefix.Length) is var bare && (CellRef.TryParse(bare, out _) || FormulaParser.IsLogical(bare)) ? bare.ToString() : null;

    /// <summary>
    /// A name as Excel shows it: between apostrophes where it reads as something else, a cell in A1 (a formula typed by
    /// numbers can name A1) or cells with points between them (A1...B2), rows and columns by their numbers in English or the
    /// culture's letters (RC, Z1S1, S in German), or a logical value of the culture's (=WAHR typed in English is ='WAHR' in
    /// German). It takes none of these back from its user (measured: ='A1' is refused). The prefix of what nobody has
    /// defined is not shown: _xludf.SUM(1,2), typed in German as =SUM(1;2), is =SUM(1,2) in English too (measured).
    /// </summary>
    static void Name(StringBuilder text, string name, Culture shown, bool byNumbers)
    {
        if (name.StartsWith("_xludf.", StringComparison.OrdinalIgnoreCase))
            name = name[7..];
        if (Calc.Evaluator.Parameter(name) is var parameter && !ReferenceEquals(parameter, name))
        {
            text.Append(parameter);
            return;
        }
        var cell = CellName(name);
        var bare = cell ?? name;
        if (!byNumbers && (cell != null && !FormulaParser.IsLogical(cell) || FormulaParser.IsCells(name)) || shown.IsByNumbers(bare) || shown.IsTrue(bare) || shown.IsFalse(bare))
            text.Append('\'').Append(bare).Append('\'');
        else
            text.Append(bare);
    }
}
