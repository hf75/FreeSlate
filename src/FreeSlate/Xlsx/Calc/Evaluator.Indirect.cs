using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Calc;

// INDIRECT: the cells a text names. The text is no formula: Excel takes one reference and nothing else, and reads it
// by rules of its own, measured from Excel 16: no operators, functions or signs; blanks only at the end, after the
// sheet's exclamation mark and around the colon; a sheet's name without apostrophes only where it is a plain word.
sealed partial class Evaluator
{
    /// <summary>
    /// The cells a text names: a cell or range ("B2", "Sheet2!A1:C3", "A:A", "A1..A3"), a defined name that stands
    /// for cells, a part of a table; or with rows and columns named by numbers ("R2C2", "R[-1]C" for the cell above
    /// the formula's; in the culture's letters and brackets, "Z2S2" and "Z(-1)S" in German). #REF! for anything else.
    /// </summary>
    public Value Indirect(string text, bool a1)
    {
        // Blanks at the end do not count; one at the start spoils the text.
        var body = text.AsSpan().TrimEnd(' ');
        if (body.Length == 0 || body[0] == ' ')
            return Value.BadReference;
        var sheet = Sheet;
        string? prefix = null;
        if (body[0] == '\'')
        {
            // A sheet between apostrophes, its own doubled, and the exclamation mark right after.
            var name = new System.Text.StringBuilder();
            var i = 1;
            while (true)
            {
                if (i >= body.Length)
                    return Value.BadReference;
                if (body[i] == '\'')
                {
                    if (i + 1 < body.Length && body[i + 1] == '\'')
                    {
                        name.Append('\'');
                        i += 2;
                        continue;
                    }
                    break;
                }
                name.Append(body[i++]);
            }
            if (i + 1 >= body.Length || body[i + 1] != '!')
                return Value.BadReference;
            prefix = name.ToString();
            body = body[(i + 2)..];
        }
        else if (body.IndexOf('!') is >= 0 and var bang)
        {
            if (body.IndexOf('[') is >= 0 and var bracket && bracket < bang)
                return Value.BadReference;
            if (!PlainSheet(body[..bang]))
                return Value.BadReference;
            prefix = body[..bang].ToString();
            body = body[(bang + 1)..];
        }
        if (prefix != null)
        {
            if (Book.Sheet(prefix) is not { HasCells: true } named)
                return Value.BadReference;
            sheet = named;
            // After the exclamation mark blanks may stand where cells are named by letters.
            if (a1)
                body = body.TrimStart(' ');
        }
        if (body.Length == 0)
            return Value.BadReference;
        if (a1 ? ByLetters(body, out var range) : ByNumbers(body, out range))
            return Value.Of(new Reference(sheet, range));
        if (body.IndexOf('!') >= 0)
            return Value.BadReference;
        // A part of a table, or a name that stands for cells.
        Value value;
        if (body.IndexOf('[') is >= 0 and var open)
        {
            // A part of a table, written the way the workbook's language writes it: its words for the parts and its
            // separator between them (in German "Sales[[#Alle];[Amount]]"; the words files use are not understood
            // there). A sheet's name before the table is accepted and means nothing.
            var tableName = open > 0 ? body[..open].ToString() : null;
            if (tableName != null && Book.Tables[tableName] == null)
                return Value.BadReference;
            if (StructuredReference.Parse(tableName, body[open..].ToString(), Book.Culture) is not { } part)
                return Value.BadReference;
            value = part.Resolve(this);
        }
        else
        {
            var name = body.ToString();
            var owner = prefix != null ? sheet : Sheet;
            var defined = Book.Names.Find(name, owner) ?? Book.Names.Find(name, null);
            if (defined == null)
            {
                // A table's name alone is its rows of data, also behind a sheet's name.
                if (Book.Tables[name] == null)
                    return Value.BadReference;
                value = Eval(new TableRefNode(name, "[]"), State.Arrays);
            }
            else if (!StandsForCells(defined, 0))
                return Value.BadReference;
            else
                value = Named(defined, State.Arrays);
        }
        return value.IsReference ? value : Value.BadReference;
    }

    /// <summary>Whether a name is written as cells (a reference, several joined by reference operators, another such name), not as a calculation that gives cells.</summary>
    bool StandsForCells(DefinedName name, int depth)
    {
        return name.Parts is { } parts && Cells(parts.Root, depth);

        bool Cells(Node node, int depth)
        {
            for (; node is BinaryNode { Joins: true } join; node = join.Left)
            {
                if (!Cells(join.Right, depth))
                    return false;
            }
            return node switch
            {
                RefNode or TableRefNode => true,
                ParenNode paren => Cells(paren.Inner, depth),
                NameNode { Sheet: null } other => depth < 8 && (Book.Names.Find(other.Name, name.Sheet) ?? Book.Names.Find(other.Name, null)) is { } next && StandsForCells(next, depth + 1),
                _ => false,
            };
        }
    }

    /// <summary>A sheet's name that may stand before the exclamation mark without apostrophes: a word of letters, digits, underscores and periods that is no logical value.</summary>
    bool PlainSheet(ReadOnlySpan<char> name)
    {
        if (name.Length == 0)
            return false;
        foreach (var c in name)
        {
            var word = char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?'
                       || c > 0x7F && char.GetUnicodeCategory(c) is System.Globalization.UnicodeCategory.LetterNumber or System.Globalization.UnicodeCategory.CurrencySymbol;
            if (!word)
                return false;
        }
        var culture = Book.Culture;
        return !name.Equals(culture.TrueText, StringComparison.OrdinalIgnoreCase) && !name.Equals(culture.FalseText, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Cells named by letters: "B2", "$B$2", "A1:C3" (the corners in any order), whole columns "A:C" and rows "1:3";
    /// blanks may stand around the colon, two periods serve as one ("A1..A3"), and a row may have zeros in front.
    /// </summary>
    static bool ByLetters(ReadOnlySpan<char> text, out RangeRef range)
    {
        range = default;
        var colon = text.IndexOf(':');
        var width = 1;
        if (colon < 0)
            (colon, width) = (text.IndexOf(".."), 2);
        if (colon < 0)
        {
            if (!Corner(text, out var row, out var column) || row < 0 || column < 0)
                return false;
            range = new RangeRef(row, column, row, column);
            return true;
        }
        if (!Corner(text[..colon].TrimEnd(' '), out var row1, out var column1) || !Corner(text[(colon + width)..].TrimStart(' '), out var row2, out var column2))
            return false;
        // Both corners are cells, or both rows, or both columns.
        if (row1 < 0 != row2 < 0 || column1 < 0 != column2 < 0)
            return false;
        range = new RangeRef(
            row1 < 0 ? 0 : Math.Min(row1, row2), column1 < 0 ? 0 : Math.Min(column1, column2),
            row1 < 0 ? Grid.Rows - 1 : Math.Max(row1, row2), column1 < 0 ? Grid.Columns - 1 : Math.Max(column1, column2));
        return true;

        // A column's letters, a row's number, or both, each with or without a dollar sign; what is not there is -1.
        static bool Corner(ReadOnlySpan<char> text, out int row, out int column)
        {
            (row, column) = (-1, -1);
            var at = 0;
            if (at < text.Length && text[at] == '$')
                at++;
            var letters = 0;
            var number = 0;
            while (at < text.Length && char.IsAsciiLetter(text[at]))
            {
                number = number * 26 + (char.ToUpperInvariant(text[at]) - 'A' + 1);
                if (++letters > 3 || number > Grid.Columns)
                    return false;
                at++;
            }
            if (letters > 0)
            {
                column = number - 1;
                if (at < text.Length && text[at] == '$')
                    at++;
            }
            var digits = at;
            long line = 0;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
            {
                line = line * 10 + (text[at] - '0');
                if (line > Grid.Rows)
                    return false;
                at++;
            }
            if (at > digits)
            {
                if (line < 1)
                    return false;
                row = (int)line - 1;
            }
            else if (letters > 0 && at > 0 && text[at - 1] == '$')
                return false;
            return at == text.Length && (row >= 0 || column >= 0);
        }
    }

    /// <summary>
    /// Cells named by numbers, in the culture's letters and brackets: "R5C3", "R[1]C[-2]" counted from the formula's
    /// cell, "RC" that cell itself, "R5" a whole row, "C3" a whole column, two corners of one kind with a colon
    /// between them. A distance counted from the formula's cell goes around the sheet's edge; one as long as the
    /// sheet names nothing. No blanks.
    /// </summary>
    bool ByNumbers(ReadOnlySpan<char> text, out RangeRef range)
    {
        range = default;
        var colon = text.IndexOf(':');
        if (!Corner(colon < 0 ? text : text[..colon], out var row1, out var column1))
            return false;
        var (row2, column2) = (row1, column1);
        if (colon >= 0 && !Corner(text[(colon + 1)..], out row2, out column2))
            return false;
        if (row1 < 0 != row2 < 0 || column1 < 0 != column2 < 0)
            return false;
        range = new RangeRef(
            row1 < 0 ? 0 : Math.Min(row1, row2), column1 < 0 ? 0 : Math.Min(column1, column2),
            row1 < 0 ? Grid.Rows - 1 : Math.Max(row1, row2), column1 < 0 ? Grid.Columns - 1 : Math.Max(column1, column2));
        return true;

        bool Corner(ReadOnlySpan<char> text, out int row, out int column)
        {
            (row, column) = (-1, -1);
            var culture = Book.Culture;
            var at = 0;
            if (at < text.Length && char.ToUpperInvariant(text[at]) == culture.RowLetter)
            {
                at++;
                if (!Coordinate(text, ref at, Row, Grid.Rows, culture, out row))
                    return false;
            }
            if (at < text.Length && char.ToUpperInvariant(text[at]) == culture.ColumnLetter)
            {
                at++;
                if (!Coordinate(text, ref at, Column, Grid.Columns, culture, out column))
                    return false;
            }
            return at == text.Length && (row >= 0 || column >= 0);
        }

        static bool Coordinate(ReadOnlySpan<char> text, ref int at, int origin, int size, Culture culture, out int value)
        {
            value = origin;
            if (at < text.Length && text[at] == culture.OffsetOpen)
            {
                var close = text[at..].IndexOf(culture.OffsetClose);
                if (close < 0)
                    return false;
                var written = text.Slice(at + 1, close - 1);
                at += close + 1;
                if (written.Length == 0)
                    return true;
                var digits = written[0] is '+' or '-' ? written[1..] : written;
                if (digits.Length == 0 || digits.Length > 9 || digits.ContainsAnyExceptInRange('0', '9'))
                    return false;
                var distance = int.Parse(digits, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture);
                if (distance >= size)
                    return false;
                value = ((origin + (written[0] == '-' ? -distance : distance)) % size + size) % size;
                return true;
            }
            var start = at;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
            if (at == start)
                return true;
            if (at - start > 9)
                return false;
            var number = int.Parse(text[start..at], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture);
            value = number - 1;
            return number >= 1 && number <= size;
        }
    }
}
