namespace FreeSlate.Xlsx.Formulas;

// What formulas of Lotus 1-2-3 have that Excel's do not, read where a sheet takes them (Worksheet.LotusEntry): functions
// behind an at sign, AND, OR and NOT between number signs. Editing/LotusEntry makes Excel's of them.
sealed partial class FormulaParser
{
    /// <summary>
    /// Whether the formula has a function behind an at sign. In such a one blanks say nothing: they are not kept, and are no
    /// intersection, nor is there a union (measured: @SUM(A1 + B1) + 1 becomes SUM(A1+B1)+1, @SUM((A1:A2,B1)) stays a text;
    /// +SUM((A1:A2,B1)) + 1 is a formula and keeps its blanks).
    /// </summary>
    bool dense;

    /// <summary>Whether an at sign stands before a name, outside texts and the names of sheets.</summary>
    static bool Signed(string text)
    {
        for (var i = 0; i < text.Length - 1; i++)
        {
            if (text[i] is '"' or '\'')
            {
                var end = text.IndexOf(text[i], i + 1);
                if (end < 0)
                    return false;
                i = end;
            }
            else if (text[i] == '@' && IsNameStart(text[i + 1]))
                return true;
        }
        return false;
    }

    /// <summary>
    /// A function behind an at sign, by its English name with the sign before it: @SUM(A1:A3), and @PI, whose parentheses
    /// Lotus does not write. An at sign before anything else is no formula here, also =@A1:A3.
    /// </summary>
    FunctionNode AtFunction()
    {
        var start = at + 1;
        var end = start;
        while (end < text.Length && IsNameChar(text[end]))
            end++;
        // By its name in the culture's language or in English.
        var word = text[start..end];
        var name = syntax.Culture!.EnglishFunction(word);
        if (end < text.Length && text[end] == '(' && Editing.LotusEntry.Knows(name))
        {
            at = end + 1;
            var arguments = Arguments(out _, out _);
            return new FunctionNode("@" + name.ToUpperInvariant(), arguments, "");
        }
        if (Editing.LotusEntry.StandsAlone(name))
        {
            at = end;
            return new FunctionNode("@" + name.ToUpperInvariant(), [], "");
        }
        throw Error("The at sign is not followed by a function");
    }

    /// <summary>A name behind a dollar sign, which stands for the cells of the name wherever the formula goes ($Rate).</summary>
    NameNode? FixedName()
    {
        var end = at + 1;
        while (end < text.Length && IsNameChar(text[end]))
            end++;
        if (!syntax.Lotus || end == at + 1 || !IsNameStart(text[at + 1]))
            return null;
        var name = text[at..end];
        at = end;
        return new NameNode(null, name);
    }

    /// <summary>The word between number signs at a place (AND, OR, NOT); null for anything else.</summary>
    string? SignedWord(int position)
    {
        if (!syntax.Lotus)
            return null;
        foreach (var word in (ReadOnlySpan<string>)["#AND#", "#OR#", "#NOT#"])
        {
            if (string.Compare(text, position, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0)
                return word[1..^1];
        }
        return null;
    }

    /// <summary>Lotus' #NOT# and what it is before, as Excel's function: the blanks before and behind the word go into the parentheses (measured).</summary>
    FunctionNode Negated(string space)
    {
        at += 5;
        var operand = Expression(Comparison, union: false);
        var first = operand;
        while (first is BinaryNode or PostfixNode)
            first = first is BinaryNode pair ? pair.Left : ((PostfixNode)first).Operand;
        first.Space = space + first.Space;
        return new FunctionNode("NOT", [operand], "");
    }

    /// <summary>
    /// Whether two points at a place join the cell before them to one behind (A1..A3), as Excel takes them from every user;
    /// what goes on behind the second cell is a name (A1..A2..B3).
    /// </summary>
    bool Points(int position) => syntax.Culture != null && position + 1 < text.Length && text[position] == '.' && text[position + 1] == '.' && CellAt(position + 2, out _, out _, out _, out _, points: false) >= 0;
}
