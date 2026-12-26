using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a database calls a table: its name, with that of the schema and the database before it where they are said.</summary>
sealed record SourceName(IReadOnlyList<string> Parts)
{
    /// <summary>The table's own name.</summary>
    public string Last => Parts[^1];

    /// <summary>The name for people: dbo.Orders.</summary>
    public string Plain => string.Join('.', Parts);

    /// <summary>The name in a list of tables, as Excel writes it: "dbo"."Orders".</summary>
    public string Quoted => string.Join('.', Parts.Select(p => $"\"{p.Replace("\"", "\"\"", StringComparison.Ordinal)}\""));

    /// <summary>The name as a source is asked for it: that of a table alone as it is, others in quotation marks, as Excel's own connections have them.</summary>
    public string Asked => Parts.Count == 1 ? Parts[0] : Quoted;

    /// <summary>Whether another name means the same table.</summary>
    public bool IsSame(SourceName other) => Parts.SequenceEqual(other.Parts, StringComparer.OrdinalIgnoreCase);

    /// <summary>What the engine behind Excel asks a source that has the table: "SELECT [Goods].*   FROM [Goods]", with the blanks it writes.</summary>
    public string Statement
    {
        get
        {
            var name = string.Join('.', Parts.Select(p => $"[{p.Replace("]", "]]", StringComparison.Ordinal)}]"));
            return $"SELECT {name}.*   FROM {name}";
        }
    }

    /// <summary>The table a statement asks for as a whole; null for any other statement.</summary>
    public static SourceName? Of(string statement)
    {
        var words = statement.Trim();
        var from = words.LastIndexOf(" FROM [", StringComparison.OrdinalIgnoreCase);
        // A name may have the words in it, too: "[Goods FROM [x]".
        while (from >= 0)
        {
            var (parts, at) = (new List<string>(), from + 6);
            while (at < words.Length && words[at] == '[')
            {
                var part = new StringBuilder();
                for (at++; at < words.Length; at++)
                {
                    if (words[at] != ']')
                        part.Append(words[at]);
                    else if (at + 1 < words.Length && words[at + 1] == ']')
                        part.Append(words[at++]);
                    else
                        break;
                }
                parts.Add(part.ToString());
                at++;
                if (at < words.Length - 1 && words[at] == '.')
                    at++;
            }
            if (at == words.Length && words[..from].TrimEnd() == $"SELECT {words[(from + 6)..]}.*")
                return new(parts);
            from = from == 0 ? -1 : words.LastIndexOf(" FROM [", from - 1, StringComparison.OrdinalIgnoreCase);
        }
        return null;
    }

    /// <summary>The table a command names; one without quotation marks is a name as a whole.</summary>
    public static SourceName Named(string text) => text.TrimStart().StartsWith('"') && List(text) is [var name] ? name : new([text.Trim()]);

    /// <summary>
    /// The tables in a list: "Goods","dbo"."Orders", or without quotation marks where the names have neither a comma nor a period that parts them (goods.csv is one).
    /// </summary>
    public static List<SourceName> List(string text)
    {
        var names = new List<SourceName>();
        for (var at = 0; at < text.Length; at++)
        {
            var parts = new List<string>();
            do
            {
                if (parts.Count > 0)
                    at++;
                while (at < text.Length && text[at] == ' ')
                    at++;
                if (at < text.Length && text[at] == '"')
                    parts.Add(Quotation(text, ref at));
                else
                {
                    var end = text.IndexOf(',', at) is >= 0 and var next ? next : text.Length;
                    parts.Add(text[at..end].Trim());
                    at = end;
                }
            }
            while (at < text.Length && text[at] == '.');
            // Whatever stands between the name and the comma behind it means nothing.
            at = at < text.Length && text.IndexOf(',', at) is >= 0 and var comma ? comma : text.Length;
            if (parts.TrueForAll(p => p.Length > 0))
                names.Add(new(parts));
        }
        return names;
    }

    /// <summary>Reads what stands in quotation marks, where two of them mean one, up to behind the last one.</summary>
    static string Quotation(string text, ref int at)
    {
        var said = new StringBuilder();
        for (at++; at < text.Length; at++)
        {
            if (text[at] != '"')
                said.Append(text[at]);
            else if (at + 1 < text.Length && text[at + 1] == '"')
                said.Append(text[at++]);
            else
                break;
        }
        at++;
        return said.ToString();
    }
}
