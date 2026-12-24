using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx;

/// <summary>
/// The code of cells as text. Where it reads the workbook, xl("A1:B3"), a file keeps the number of an argument of the cell's formula,
/// xl(%P2%), whose references change with rows and columns as those of all formulas do ([MS-XLSX] 2.3.10.4). The number stands for the
/// text with its quotes, and Excel shows it in double ones (measured).
/// </summary>
static class PythonText
{
    /// <summary>The texts the code gives the function xl first, by where they begin and end, with their quotes.</summary>
    public static List<(int Start, int End)> Names(string code)
    {
        var found = new List<(int, int)>();
        for (var at = 0; at < code.Length;)
        {
            var c = code[at];
            if (c == '#')
            {
                at = code.IndexOf('\n', at) is >= 0 and var line ? line : code.Length;
                continue;
            }
            if (c is '"' or '\'')
            {
                at = AfterText(code, at);
                continue;
            }
            if (!char.IsLetter(c) && c != '_')
            {
                // A number's letters are no name: 1e5.
                at++;
                while (char.IsAsciiDigit(c) && at < code.Length && char.IsLetterOrDigit(code[at]))
                    at++;
                continue;
            }
            var start = at;
            while (at < code.Length && (char.IsLetterOrDigit(code[at]) || code[at] == '_'))
                at++;
            if (at - start != 2 || code[start] != 'x' || code[start + 1] != 'l' || start > 0 && code[start - 1] == '.')
                continue;
            var open = Blanks(code, at);
            if (open >= code.Length || code[open] != '(')
                continue;
            var quote = Blanks(code, open + 1);
            if (quote >= code.Length || code[quote] is not ('"' or '\'') || string.CompareOrdinal(code, quote + 1, new string(code[quote], 2), 0, 2) == 0)
                continue;
            at = AfterText(code, quote);
            if (at - 1 > quote && code[at - 1] == code[quote])
                found.Add((quote, at));
        }
        return found;
    }

    static int Blanks(string code, int at)
    {
        while (at < code.Length && char.IsWhiteSpace(code[at]))
            at++;
        return at;
    }

    /// <summary>Where a text that begins with a quote ends: behind its last quote, or three; at the end of the line where it has none.</summary>
    static int AfterText(string code, int at)
    {
        var quote = code[at];
        var three = at + 2 < code.Length && code[at + 1] == quote && code[at + 2] == quote;
        for (at += three ? 3 : 1; at < code.Length; at++)
        {
            if (code[at] == '\\')
                at++;
            else if (code[at] == quote && (!three || at + 2 < code.Length && code[at + 1] == quote && code[at + 2] == quote))
                return at + (three ? 3 : 1);
            else if (code[at] == '\n' && !three)
                return at;
        }
        return code.Length;
    }

    /// <summary>What a text says that is written with backslashes: a quote or a backslash after one is itself.</summary>
    static string Plain(string written)
    {
        if (!written.Contains('\\'))
            return written;
        var text = new StringBuilder(written.Length);
        for (var i = 0; i < written.Length; i++)
            text.Append(written[i] == '\\' && i + 1 < written.Length && written[i + 1] is '\\' or '"' or '\'' ? written[++i] : written[i]);
        return text.ToString();
    }

    /// <summary>The code with the numbers of arguments in place of what it reads, as far as <paramref name="numberOf"/> has one for it.</summary>
    public static string Stored(string code, Func<string, int?> numberOf)
    {
        var text = new StringBuilder();
        var done = 0;
        foreach (var (start, end) in Names(code))
        {
            if (numberOf(Plain(code[(start + 1)..(end - 1)])) is not { } number)
                continue;
            text.Append(code, done, start - done).Append(CultureInfo.InvariantCulture, $"%P{number}%");
            done = end;
        }
        return text.Append(code, done, code.Length - done).ToString();
    }

    /// <summary>The code as a cell shows it: with what the arguments of its formula say in place of their numbers.</summary>
    public static string Shown(string code, Func<int, string?> argument)
    {
        var text = new StringBuilder();
        var done = 0;
        for (var at = code.IndexOf("%P", StringComparison.Ordinal); at >= 0; at = code.IndexOf("%P", at + 1, StringComparison.Ordinal))
        {
            var end = at + 2;
            while (end < code.Length && char.IsAsciiDigit(code[end]))
                end++;
            if (at < done || end == at + 2 || end >= code.Length || code[end] != '%' || !int.TryParse(code.AsSpan(at + 2, end - at - 2), NumberStyles.None, CultureInfo.InvariantCulture, out var number)
                || argument(number) is not { } said)
                continue;
            text.Append(code, done, at - done).Append('"').Append(said.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\"", "\\\"", StringComparison.Ordinal)).Append('"');
            done = end + 1;
        }
        return text.Append(code, done, code.Length - done).ToString();
    }
}
