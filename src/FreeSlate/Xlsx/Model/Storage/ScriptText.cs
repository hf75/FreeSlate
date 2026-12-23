using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Takes apart the script in which a model's measures stand: statements like CREATE MEASURE 'Sales'[Total]=SUM(Sales[Amount]); one after the
/// other, with comments in between.
/// </summary>
static class ScriptText
{
    /// <summary>The statements of a script without their semicolons, the comments before them left out, and where each ends, its semicolon included.</summary>
    public static List<(string Text, int Start, int End)> Statements(string script)
    {
        var result = new List<(string, int, int)>();
        for (var at = 0; at < script.Length;)
        {
            at = SkipSpace(script, at);
            var end = at;
            while (end < script.Length && script[end] != ';')
                end = SkipToken(script, end);
            var statement = script[at..end].TrimEnd();
            if (statement.Length > 0)
                result.Add((statement, at, Math.Min(script.Length, end + 1)));
            at = end + 1;
        }
        return result;
    }

    /// <summary>
    /// A formula as the end of a statement. One that ends with a comment to the end of the line needs another line, as the semicolon would belong
    /// to the comment else.
    /// </summary>
    /// <exception cref="FormatException">It would not end where it does: a quotation mark or bracket is open, or there is a semicolon.</exception>
    public static string Closed(string formula)
    {
        formula = formula.Trim();
        for (var at = 0; at < formula.Length;)
        {
            if (formula[at] == ';')
                throw new FormatException("A semicolon stands in it.");
            var next = SkipToken(formula, at);
            if (next == formula.Length)
            {
                if (IsComment(formula, at))
                    return formula[at + 1] == '*' && !formula.EndsWith("*/", StringComparison.Ordinal) ? throw new FormatException("A comment does not end.") : formula + "\n";
                if (formula[at] is '"' or '\'' or '[' && !IsQuoted(formula.AsSpan(at)))
                    throw new FormatException("A quotation mark or bracket is missing.");
            }
            at = next;
        }
        return formula.Length > 0 ? formula : throw new FormatException("It is empty.");
    }

    /// <summary>Whether what begins with a mark ends with its counterpart: an even number of those at the end stands for marks within.</summary>
    static bool IsQuoted(ReadOnlySpan<char> text)
    {
        var close = text[0] == '[' ? ']' : text[0];
        var inner = text[1..];
        var count = inner.Length - inner.TrimEnd(close).Length;
        return count % 2 == 1;
    }

    /// <summary>The place behind blanks and comments.</summary>
    public static int SkipSpace(string text, int at)
    {
        while (at < text.Length)
        {
            if (char.IsWhiteSpace(text[at]))
                at++;
            else if (IsComment(text, at))
                at = SkipToken(text, at);
            else
                break;
        }
        return at;
    }

    static bool IsComment(string text, int at) => at + 1 < text.Length && (text[at], text[at + 1]) is ('-', '-') or ('/', '/') or ('/', '*');

    /// <summary>The place behind a text, a name in quotation marks or brackets, a comment, or else a single character.</summary>
    static int SkipToken(string text, int at)
    {
        switch (text[at])
        {
            case '"' or '\'':
                return SkipQuoted(text, at, text[at]);
            case '[':
                return SkipQuoted(text, at, ']');
            case '/' when at + 1 < text.Length && text[at + 1] == '*':
                at = text.IndexOf("*/", at + 2, StringComparison.Ordinal);
                return at < 0 ? text.Length : at + 2;
            case '-' or '/' when IsComment(text, at):
                at = text.AsSpan(at).IndexOfAny('\r', '\n') is >= 0 and var line ? at + line : text.Length;
                return at;
            default:
                return at + 1;
        }
    }

    /// <summary>The place behind what begins with a mark and ends with one; two ending marks stand for one within it.</summary>
    static int SkipQuoted(string text, int at, char end)
    {
        for (at++; at < text.Length; at++)
        {
            if (text[at] != end)
                continue;
            if (at + 1 < text.Length && text[at + 1] == end)
                at++;
            else
                return at + 1;
        }
        return text.Length;
    }

    /// <summary>Reads word after word of a statement; quotation marks and brackets are taken off names.</summary>
    public ref struct Reader(string text)
    {
        int at = SkipSpace(text, 0);

        /// <summary>What has not been read.</summary>
        public readonly string Rest => text[at..];

        public readonly bool AtEnd => at >= text.Length;

        /// <summary>Goes past a word or a sign if it comes next; case does not count.</summary>
        public bool Take(string word)
        {
            if (string.Compare(text, at, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) != 0)
                return false;
            var end = at + word.Length;
            if (IsWord(word[^1]) && end < text.Length && IsWord(text[end]))
                return false;
            at = SkipSpace(text, end);
            return true;
        }

        /// <summary>A name, bare ('Sales' or [Total] or Sales); empty where none comes next.</summary>
        public string Name()
        {
            if (AtEnd)
                return "";
            var start = at;
            int end;
            string name;
            if (text[at] is '\'' or '[' or '"')
            {
                var close = text[at] == '[' ? ']' : text[at];
                end = SkipQuoted(text, at, close);
                name = text[(start + 1)..Math.Max(start + 1, end - 1)].Replace($"{close}{close}", close.ToString(), StringComparison.Ordinal);
            }
            else
            {
                for (end = at; end < text.Length && IsWord(text[end]); end++) { }
                name = text[start..end];
            }
            at = SkipSpace(text, end);
            return name;
        }

        /// <summary>An expression up to a comma that stands outside of brackets and texts.</summary>
        public string Expression()
        {
            int start = at, end = at, depth = 0;
            while (end < text.Length && (depth > 0 || text[end] != ','))
            {
                depth += text[end] switch { '(' or '{' => 1, ')' or '}' => -1, _ => 0 };
                end = SkipToken(text, end);
            }
            var expression = text[start..end].TrimEnd();
            at = end < text.Length ? SkipSpace(text, end + 1) : end;
            return expression;
        }

        static bool IsWord(char c) => char.IsLetterOrDigit(c) || c == '_';
    }

    /// <summary>A name in the marks that enclose it: 'Sales', [Total].</summary>
    public static string Quote(string name, char open, char close)
    {
        var text = new StringBuilder(name.Length + 2).Append(open);
        foreach (var c in name)
        {
            text.Append(c);
            if (c == close)
                text.Append(c);
        }
        return text.Append(close).ToString();
    }
}
