using System.Globalization;

namespace FreeSlate.Xlsx.Formulas;

// References that name rows and columns by numbers: R1C1, R[1]C[-1], RC, R1, C[2]:C[4], in German Z1S1, Z(1)S(-1).
sealed partial class FormulaParser
{
    /// <summary>What stands after the letter of a row or a column.</summary>
    enum Written : byte
    {
        /// <summary>Nothing: the formula's own.</summary>
        Own,
        /// <summary>A distance in brackets.</summary>
        Distance,
        /// <summary>The number itself.</summary>
        Number,
        /// <summary>A number no row or column has.</summary>
        Beyond,
    }

    /// <summary>A row or a column of a reference: its place on the sheet, or its distance from the formula's.</summary>
    readonly record struct Line(int Value, bool Absolute);

    /// <summary>
    /// The row or the column a letter begins at a place, with what follows the letter: its number, a distance in
    /// brackets (around the sheet's edge: RC[16383] in column D is column C), or nothing. The place moves behind it.
    /// </summary>
    Written LineAt(ref int position, int origin, int size, out Line line)
    {
        line = default;
        var i = position + 1;
        if (i < text.Length && text[i] == syntax.Letters.OffsetOpen)
        {
            var from = ++i;
            if (i < text.Length && text[i] is '+' or '-')
                i++;
            var digits = i;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
                i++;
            if (i >= text.Length || text[i] != syntax.Letters.OffsetClose)
            {
                // Round brackets that hold anything else are arguments: in German =Z(1;2) calls the whole row. A bracket
                // left open after a number Excel does not close (=Z(1 is refused).
                if (syntax.Letters.OffsetOpen != '(' || i >= text.Length)
                    throw Error("A distance in brackets is a whole number");
                position++;
                return Written.Own;
            }
            while (digits < i - 1 && text[digits] == '0')
                digits++;
            // Nothing, or a sign alone, is no distance.
            var distance = 0;
            if (i - digits > 9 || i > digits && !int.TryParse(text.AsSpan(digits, i - digits), NumberStyles.None, CultureInfo.InvariantCulture, out distance) || distance >= size)
                throw Error("A distance is longer than the sheet");
            line = new Line(((origin + (text[from] == '-' ? -distance : distance)) & (size - 1)) - origin, false);
            position = i + 1;
            return Written.Distance;
        }
        var start = i;
        while (i < text.Length && char.IsAsciiDigit(text[i]))
            i++;
        position++;
        if (i == start)
            return Written.Own;
        while (start < i && text[start] == '0')
            start++;
        if (start == i || i - start > 7 || int.Parse(text.AsSpan(start, i - start), NumberStyles.None, CultureInfo.InvariantCulture) is var number && number > size)
            return Written.Beyond;
        line = new Line(number - 1, true);
        position = i;
        return Written.Number;
    }

    /// <summary>The cells, rows or columns named by numbers at a place of a formula that need not be finished; the place moves behind them. Null where none are named.</summary>
    public static RefNode? NumbersAt(string text, ref int at, int row, int column, Culture culture)
    {
        var parser = new FormulaParser(text, row, column, Syntax.Typed(culture, true)) { at = at, begun = true };
        try
        {
            if (parser.ByNumbers(null) is not { } cells)
                return null;
            at = parser.at;
            return cells;
        }
        catch (FormulaException)
        {
            return null;
        }
    }

    bool IsLetter(int position, char letter) => position < text.Length && char.ToUpperInvariant(text[position]) == letter;

    /// <summary>Whether a dot behind cells begins a field whatever follows it, as in a formula that need not be finished.</summary>
    bool begun;

    /// <summary>Whether a reference by numbers goes on at a place as none does: with the characters of a name, but not with the dot of a field.</summary>
    bool RunsOn(int position) => position < text.Length && IsNameChar(text[position]) && !(text[position] == '.' && (begun || FieldsAt(position) >= 0));

    /// <summary>
    /// A reference by numbers at the current place, alone or after a sheet's exclamation mark; null for anything else.
    /// Whole rows and whole columns are one reference with those after a colon (R1:R3, C:C[2]), cells after a sheet too
    /// (elsewhere the colon joins them as in A1). As Excel reads them, measured (questions/r1c1):
    /// - a word that begins as a reference with a number and goes on as a name does is refused, not taken for a name:
    ///   =R1C1x, =R1x, =C1R1, =R1C16385; =RCx, =R_1, =R0C0, =R1048577C1, =RC16385 and =CR are names;
    /// - columns by their numbers after a row, and rows by theirs before a column, are the cells between: =R1C1:C3 is
    ///   $A$1:$C$1 and =R1:R3C3 is $C$1:$C$3, where =R1C1:C is the cell, a colon and the whole column;
    /// - a dot behind a number or a distance names a field, =RC[-1].Name; =RC.Name is a name.
    /// </summary>
    RefNode? ByNumbers(SheetPrefix? sheet)
    {
        var letters = syntax.Letters;
        var i = at;
        Line r1 = default, r2, c1 = default, c2;
        var (row1, column1) = (Written.Own, Written.Own);
        var (hasRow, hasColumn, area) = (IsLetter(i, letters.RowLetter), false, false);
        if (hasRow && (row1 = LineAt(ref i, row, Grid.Rows, out r1)) == Written.Beyond)
            return null;
        r2 = r1;
        if (row1 == Written.Number && i < text.Length && text[i] == ':' && IsLetter(i + 1, letters.RowLetter))
        {
            var next = i + 1;
            if (LineAt(ref next, row, Grid.Rows, out var last) == Written.Number && IsLetter(next, letters.ColumnLetter))
                (r2, i, area) = (last, next, true);
        }
        if (IsLetter(i, letters.ColumnLetter))
        {
            hasColumn = true;
            column1 = LineAt(ref i, column, Grid.Columns, out c1);
            if (column1 == Written.Beyond)
                return row1 == Written.Own ? null : throw Refused();
        }
        c2 = c1;
        if (!hasRow && !hasColumn || i < text.Length && text[i] == '!')
            return null;
        if (row1 == Written.Own && column1 == Written.Own ? i < text.Length && IsNameChar(text[i]) : RunsOn(i))
            return row1 == Written.Own && column1 == Written.Own ? null : throw Refused();
        if (hasRow && column1 == Written.Number && i < text.Length && text[i] == ':' && IsLetter(i + 1, letters.ColumnLetter))
        {
            var next = i + 1;
            if (LineAt(ref next, column, Grid.Columns, out var last) == Written.Number && !(RunsOn(next) || next < text.Length && text[next] == '!'))
                (c2, i, area) = (last, next, true);
        }
        at = i;
        // Rows with rows, columns with columns; the blank before the colon is no operator (=R1 :R3 is $1:$3, =R1: R3 stays).
        while (!hasRow || !hasColumn ? i < text.Length && text[i] == ' ' : false)
            i++;
        if (!area && i < text.Length && text[i] == ':' && IsLetter(i + 1, hasRow ? letters.RowLetter : letters.ColumnLetter) && (sheet != null || !hasRow || !hasColumn))
        {
            var next = i + 1;
            Line row2 = default, column2 = default;
            var read = true;
            var own = true;
            if (hasRow)
            {
                var written = LineAt(ref next, row, Grid.Rows, out row2);
                (read, own) = (written != Written.Beyond, written == Written.Own);
            }
            if (read && hasColumn)
            {
                var written = Written.Beyond;
                read = IsLetter(next, letters.ColumnLetter) && (written = LineAt(ref next, column, Grid.Columns, out column2)) != Written.Beyond;
                own &= written == Written.Own;
            }
            if (read && !(own ? next < text.Length && IsNameChar(text[next]) : RunsOn(next)) && !(next < text.Length && text[next] == '!'))
                (r2, c2, at, area) = (row2, column2, next, true);
        }
        if (!hasRow)
            (r1, r2) = (new Line(0, true), new Line(Grid.Rows - 1, true));
        if (!hasColumn)
            (c1, c2) = (new Line(0, true), new Line(Grid.Columns - 1, true));
        return new RefNode
        {
            Sheet = sheet, Kind = !hasColumn ? RefKind.Rows : !hasRow ? RefKind.Columns : area ? RefKind.Area : RefKind.Cell,
            Row1 = r1.Value, RowAbsolute1 = r1.Absolute, Column1 = c1.Value, ColumnAbsolute1 = c1.Absolute,
            Row2 = r2.Value, RowAbsolute2 = r2.Absolute, Column2 = c2.Value, ColumnAbsolute2 = c2.Absolute,
        };

        FormulaException Refused() => Error("A reference by numbers goes on as none does");
    }
}
