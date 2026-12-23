using System.Text;

namespace FreeSlate.Xlsx.Formulas;

/// <summary>
/// The fields of rich values in formulas: =A1.Population is typed and shown, _FV(A1,"Population") is what files have;
/// a name in brackets, =A1.[First name], has TRUE for a third argument there. Measured with Excel 16.0.20625:
/// <list type="bullet">
/// <item>The dot binds less tightly than the colon and the at sign (A1:A4.Population is a field of each cell, @A1:A4.Population
/// that of the formula's row) and tighter than all that calculates (-A1.Population, A1.Population%).</item>
/// <item>Without brackets a field's name is a letter or a digit, then letters, digits and underscores (A1.1a, A1.Größe, A1.a_b);
/// what goes on otherwise is a name as it was before there were fields: A1..Name, A1._a, A1.a? and A1.Name. are #NAME?, and so
/// is A1.R1C1, in German A1.Z1S1 (but (A1).R1C1 is a field). A function's name is one (CHI2.INV in Swedish), before other
/// parentheses a field is what it is elsewhere (=A1.Name(1) is #VALUE!). A defined name takes a field in brackets only
/// (Capital.[Name]; Capital.Name is a longer name), the names LET and LAMBDA give take both.</item>
/// <item>A field is no reference: where only one may stand, A1 refuses it, and by numbers, as Excel reads then, A1 and A1.Name are
/// names: =ROW(A1.Name), =A1.Name:B2 (B2 a name, too) and =A1.Name# are #NAME?.</item>
/// <item>In brackets an apostrophe stands before each apostrophe and bracket of the name, [Quote''s] and [a'[b]; Excel refuses
/// one before anything else and a bracket without one.</item>
/// <item>The function of files is not typed: =_FV(A1,"Population") is refused.</item>
/// <item>Behind cells named by numbers a field stands as behind others, whatever its name (=RC[-3].Population, =R1C1:R3C1.Name,
/// =C1.Name of a whole column, =R1C1.R1C1); only =RC.Name, the row and the column of the formula's own cell, is a name.</item>
/// </list>
/// </summary>
sealed partial class FormulaParser
{
    /// <summary>Whether a cell before a dot is the beginning of a name: after a colon whose left side is one.</summary>
    bool names;

    /// <summary>
    /// The place behind the fields named at a dot after a value, -1 where none are: always in the notation of files, and where
    /// the word goes on as no field can.
    /// </summary>
    int FieldsAt(int position)
    {
        if (!syntax.Fields || names)
            return -1;
        var i = position;
        // After a cell's word a field that reads like a cell with counted rows and columns makes the whole a name.
        var cell = !syntax.ByNumbers && position > 0 && char.IsAsciiLetterOrDigit(text[position - 1]);
        do
        {
            i++;
            if (i < text.Length && text[i] == '[')
            {
                i = Bracketed(i, null);
                if (i < 0)
                    return -1;
                continue;
            }
            var start = i;
            while (i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] == '_' && i > start))
                i++;
            if (i == start || cell && IsCounted(text.AsSpan(start, i - start), syntax.Letters))
                return -1;
        }
        while (i < text.Length && text[i] == '.');
        if (i < text.Length && (IsNameChar(text[i]) || text[i] == '!'))
            return -1;
        return cell && i < text.Length && text[i] == '(' && IsFunction(WordBefore(position) + text[position..i]) ? -1 : i;
    }

    /// <summary>Whether a word names a function in the language of the formula: CHI2.INV( in Swedish, LOG10.LICZBY.ZESP( in Polish.</summary>
    bool IsFunction(string word) => Calc.Functions.Find(syntax.Culture?.EnglishFunction(word) ?? word) != null;

    /// <summary>Whether a word is a cell where rows and columns are counted, R1C1 (measured: A1.R1C1 is a name; in German A1.Z1S1 is, and A1.R1C1 none).</summary>
    static bool IsCounted(ReadOnlySpan<char> word, Culture letters)
    {
        if (char.ToUpperInvariant(word[0]) != letters.RowLetter)
            return false;
        var i = 1;
        while (i < word.Length && char.IsAsciiDigit(word[i]))
            i++;
        return i > 1 && i + 1 < word.Length && char.ToUpperInvariant(word[i]) == letters.ColumnLetter && char.IsAsciiDigit(word[i + 1]);
    }

    /// <summary>The place behind the bracket that closes the one at a place, -1 where the name between them is none; the name itself.</summary>
    int Bracketed(int position, StringBuilder? name)
    {
        for (var i = position + 1; i < text.Length; i++)
        {
            var c = text[i];
            if (c == ']')
                return i + 1;
            if (c == '[')
                return -1;
            if (c == '\'' && (++i >= text.Length || (c = text[i]) is not ('\'' or '[' or ']')))
                return -1;
            name?.Append(c);
        }
        return -1;
    }

    /// <summary>Whether the character at a place goes on with a name: the dot before a field does not.</summary>
    bool GoesOn(int position) => IsNameChar(text[position]) && !(text[position] == '.' && FieldsAt(position) >= 0);

    /// <summary>Reads the fields at the dot after a value, up to a place found for them.</summary>
    Node Fields(Node value, int end)
    {
        // What the cell and its fields are where a name is meant.
        var word = value is RefNode { Kind: RefKind.Cell, Sheet: null, RowAbsolute1: false, ColumnAbsolute1: false } && at > 0 && (char.IsAsciiDigit(text[at - 1])) ? WordBefore(at) : null;
        var count = depth;
        while (at < end)
        {
            if (++count > Deepest)
                throw Error("The formula nests too deeply");
            var start = ++at;
            FunctionNode field;
            if (text[at] == '[')
            {
                var name = new StringBuilder();
                at = Bracketed(at, name);
                field = new FunctionNode(Calc.Functions.FieldNotation, [value, new TextNode(name.ToString()), new LogicalNode(true, "TRUE")], "");
                word = null;
            }
            else
            {
                while (at < end && text[at] != '.')
                    at++;
                field = new FunctionNode(Calc.Functions.FieldNotation, [value, new TextNode(text[start..at])], "") { Word = word == null ? null : word += "." + text[start..at] };
            }
            (field.Space, value.Space) = (value.Space, "");
            value = field;
        }
        return value;
    }

    /// <summary>The cell written right before a place, as it was typed.</summary>
    string WordBefore(int position)
    {
        var start = position;
        while (start > 0 && char.IsAsciiLetterOrDigit(text[start - 1]))
            start--;
        return text[start..position];
    }

    /// <summary>A name's fields in brackets, x.[First name]: the word read up to the bracket ends with the dot that belongs to them.</summary>
    bool EndsBeforeField(string word) => syntax.Fields && word.Length > 1 && word[^1] == '.' && word[^2] != '.' && Bracketed(at, null) >= 0;

    /// <summary>
    /// The field of a value a function of files stands for, where it is written with a dot; null where it is a function like
    /// another. A name in a cell shows as none (=A1., measured), one that is calculated Excel does not show at all.
    /// </summary>
    public static (Node Value, string Name, bool Bracketed)? FieldOf(FunctionNode function) =>
        function.Arguments is [var value, TextNode or RefNode, ..] && function.Arguments is [_, _] or [_, _, LogicalNode or NumberNode or MissingNode]
        && Calc.Functions.Plain(function.Name).Equals(Calc.Functions.FieldNotation, StringComparison.OrdinalIgnoreCase)
            ? (value, (function.Arguments[1] as TextNode)?.Value ?? "", function.Arguments is [_, _, LogicalNode { Value: true } or NumberNode { Value: not 0 }]) : null;

    /// <summary>Whether a field's name can be written without brackets.</summary>
    static bool IsBare(string name)
    {
        for (var i = 0; i < name.Length; i++)
        {
            if (!char.IsLetterOrDigit(name[i]) && (i == 0 || name[i] != '_'))
                return false;
        }
        return name.Length > 0;
    }

    /// <summary>A field's name as it is written after its dot.</summary>
    public static string FieldName(string name, bool bracketed) =>
        !bracketed && (name.Length == 0 || IsBare(name)) ? name : "[" + name.Replace("'", "''").Replace("[", "'[").Replace("]", "']") + "]";

    /// <summary>
    /// A name that LET or LAMBDA gave, with fields: x.Mayor.Age. The name is the longest beginning of the word that was given.
    /// </summary>
    public static Node? Fields(NameNode name, Func<string, bool> given)
    {
        for (var dot = name.Name.LastIndexOf('.'); dot > 0; dot = name.Name.LastIndexOf('.', dot - 1))
        {
            if (!given(name.Name[..dot]))
                continue;
            var parts = name.Name[(dot + 1)..].Split('.');
            if (parts.Length > Deepest || !System.Array.TrueForAll(parts, IsBare))
                return null;
            Node value = new NameNode(null, name.Name[..dot]);
            foreach (var part in parts)
                value = new FunctionNode(Calc.Functions.FieldNotation, [value, new TextNode(part)], "");
            value.Space = name.Space;
            return value;
        }
        return null;
    }
}
