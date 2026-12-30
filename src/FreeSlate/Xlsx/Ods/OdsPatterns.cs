using System.Text;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// The patterns of Excel's filters, in which * stands for any text, ? for any sign and ~ says that the sign behind it stands for itself, and
/// what OpenDocument has for them: regular expressions (table:operator="match").
/// </summary>
static class OdsPatterns
{
    const string Wild = "*?~", Signs = "\\^$.|?*+()[]{}";

    /// <summary>A text as a pattern of itself.</summary>
    public static string Literal(string text) => string.Concat(text.Select(c => Wild.Contains(c) ? "~" + c : c.ToString()));

    /// <summary>The regular expression of a pattern, as Excel writes it; null for a text without any wild sign.</summary>
    /// <param name="plain">The text of a pattern that has none.</param>
    public static string? Expression(string pattern, out string plain)
    {
        var (expression, text, wild) = (new StringBuilder(), new StringBuilder(), false);
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c is '*' or '?')
            {
                wild = true;
                expression.Append(c == '*' ? ".*" : ".");
                continue;
            }
            if (c == '~' && i + 1 < pattern.Length && Wild.Contains(pattern[i + 1]))
                c = pattern[++i];
            text.Append(c);
            if (Signs.Contains(c))
                expression.Append('\\');
            expression.Append(c);
        }
        plain = text.ToString();
        return wild ? expression.ToString() : null;
    }

    /// <summary>The pattern that finds what a regular expression finds; null where the expression asks for more than one can.</summary>
    /// <param name="whole">Whether the expression has to fit the whole text of a cell, not a part of it.</param>
    public static string? Pattern(string expression, bool whole)
    {
        var (pattern, open, ends) = (new StringBuilder(), !whole, !whole);
        for (var i = 0; i < expression.Length; i++)
        {
            var c = expression[i];
            switch (c)
            {
                case '^' when i == 0:
                    open = false;
                    break;
                case '$' when i == expression.Length - 1:
                    ends = false;
                    break;
                case '.':
                    var many = i + 1 < expression.Length ? expression[i + 1] : ' ';
                    pattern.Append(many switch { '*' => "*", '+' => "?*", _ => "?" });
                    if (many is '*' or '+')
                        i++;
                    break;
                case '\\' when i + 1 < expression.Length && !char.IsLetterOrDigit(expression[i + 1]):
                    pattern.Append(Literal(expression[++i].ToString()));
                    break;
                default:
                    if (Signs.Contains(c))
                        return null;
                    pattern.Append(Literal(c.ToString()));
                    break;
            }
        }
        if (open && !(pattern.Length > 0 && pattern[0] == '*'))
            pattern.Insert(0, '*');
        if (ends && (pattern.Length == 0 || pattern[^1] != '*' || pattern.Length > 1 && pattern[^2] == '~'))
            pattern.Append('*');
        return pattern.ToString();
    }

    /// <summary>
    /// A pattern in words of LibreOffice's own, which hold for one condition: where a filter has conditions of any other kind too, it reads the
    /// expressions beside them as mere texts (measured). Null for a pattern it has no word for.
    /// </summary>
    public static (string Operator, string Value)? Word(string pattern, bool not)
    {
        var (before, after) = (pattern.StartsWith('*'), pattern.Length > 1 && pattern.EndsWith('*') && !pattern.EndsWith("~*", StringComparison.Ordinal));
        if (!before && !after || Expression(pattern[(before ? 1 : 0)..^(after ? 1 : 0)], out var text) != null || text.Length == 0)
            return null;
        return (before && after ? not ? "does-not-contain" : "contains" : before ? not ? "does-not-end-with" : "ends-with" : not ? "does-not-begin-with" : "begins-with", text);
    }
}
