using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Connection strings: names and values with equals signs between them and semicolons behind, a value with a semicolon or
/// quotation marks in it between quotation marks, those in it doubled.
/// </summary>
static class ConnectionWords
{
    /// <summary>The parts of a string: where each begins and ends (its semicolon not counted), its name and its value without quotation marks.</summary>
    public static List<(int Start, int End, string Name, string Value)> Read(string text)
    {
        var parts = new List<(int, int, string, string)>();
        var at = 0;
        while (at < text.Length)
        {
            var start = at;
            var equals = -1;
            while (at < text.Length && text[at] != ';')
            {
                if (text[at] == '=' && equals < 0)
                {
                    equals = at++;
                    while (at < text.Length && text[at] == ' ')
                        at++;
                    // A value in quotation marks, single ones, or braces, as ODBC writes the name of a driver.
                    if (at < text.Length && text[at] is '"' or '\'' or '{')
                    {
                        var close = text[at] == '{' ? '}' : text[at];
                        at++;
                        while (at < text.Length)
                        {
                            if (text[at++] != close)
                                continue;
                            if (at < text.Length && text[at] == close)
                                at++;
                            else
                                break;
                        }
                    }
                }
                else
                    at++;
            }
            if (equals >= 0)
            {
                var value = text[(equals + 1)..at].Trim();
                if (value.Length > 1 && value[0] is '"' or '\'' && value[^1] == value[0])
                    value = value[1..^1].Replace(new string(value[0], 2), value[0].ToString(), StringComparison.Ordinal);
                parts.Add((start, at, text[start..equals].Trim(), value));
            }
            at++;
        }
        return parts;
    }

    /// <summary>The value of a name (letters in either case); null where the string has none.</summary>
    public static string? Value(string text, string name)
    {
        foreach (var (_, _, said, value) in Read(text))
        {
            if (string.Equals(said, name, StringComparison.OrdinalIgnoreCase))
                return value;
        }
        return null;
    }

    static bool IsPassword(string name) => name.Equals("Password", StringComparison.OrdinalIgnoreCase) || name.Equals("PWD", StringComparison.OrdinalIgnoreCase)
        || name.EndsWith(" Password", StringComparison.OrdinalIgnoreCase);

    public static bool HasPassword(string text) => Read(text).Exists(p => IsPassword(p.Name) && p.Value.Length > 0);

    /// <summary>The string without its password: the part goes with its semicolon.</summary>
    public static string WithoutPassword(string text)
    {
        var parts = Read(text);
        if (!parts.Exists(p => IsPassword(p.Name)))
            return text;
        var made = new StringBuilder(text);
        for (var i = parts.Count - 1; i >= 0; i--)
        {
            if (IsPassword(parts[i].Name))
                made.Remove(parts[i].Start, Math.Min(parts[i].End + 1, text.Length) - parts[i].Start);
        }
        return made.ToString();
    }

    /// <summary>The query a connection string loads: the Location for the provider of queries; null for another provider.</summary>
    public static string? QueryOf(string text) =>
        text.Contains(WorkbookConnections.QueryProvider, StringComparison.OrdinalIgnoreCase) && string.Equals(Value(text, "Provider"), WorkbookConnections.QueryProvider, StringComparison.OrdinalIgnoreCase) ? Value(text, "Location") : null;

    /// <summary>The string that loads a query, as Excel writes it: the query's name in quotation marks where it has blanks or signs.</summary>
    public static string OfQuery(string query) =>
        $"Provider={WorkbookConnections.QueryProvider};Data Source=$Workbook$;Location={(query.AsSpan().IndexOfAny(";=\"' ") >= 0 ? "\"" + query.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"" : query)};Extended Properties=\"\"";

    /// <summary>What a connection asks the provider of queries for: all of the query's rows.</summary>
    public static string CommandOf(string query) => $"SELECT * FROM [{query.Replace("]", "]]", StringComparison.Ordinal)}]";

    /// <summary>The string with another value for a name.</summary>
    public static string With(string text, string name, string value)
    {
        foreach (var (start, end, said, _) in Read(text))
        {
            if (string.Equals(said, name, StringComparison.OrdinalIgnoreCase))
                return $"{text[..start]}{said}={(value.AsSpan().IndexOfAny(";=\"' ") >= 0 ? "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"" : value)}{text[end..]}";
        }
        return text;
    }
}
