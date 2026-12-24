using FreeSlate.Mashup;

namespace FreeSlate.Xlsx.Queries;

// The types of columns, told from their values.
public sealed partial class QueryEditor
{
    /// <summary>How many rows are looked at, as Microsoft's page on data types says.</summary>
    const int TypeRows = 200;

    /// <summary>
    /// The types the first rows of columns have. Empty cells and errors tell nothing; a column with nothing else may hold
    /// anything, and so does one whose values are of several sorts. Those with tables, lists and the like are left out.
    /// </summary>
    /// <param name="columns">The columns; none for all.</param>
    List<(string Column, string Type)> Detected(IReadOnlyList<string> columns)
    {
        var table = Table is { } seen && (seen.Rows.Count >= TypeRows || !seen.HasMore) ? seen : Look();
        if (table is not { Kind: QueryResult.Table })
            return [];
        var engine = new MashupEngine(Query.Workbook.Queries.Host);
        var found = new List<(string, string)>();
        for (var i = 0; i < table.Columns.Count; i++)
        {
            var column = table.Columns[i];
            if (columns.Count > 0 && !columns.Contains(column.Name))
                continue;
            var place = i;
            var cells = table.Rows.Take(TypeRows).Select(r => r[place]).Where(c => c.Kind is not (QueryResult.Null or QueryResult.Error)).ToList();
            if (cells.Exists(c => c.IsLink))
                continue;
            // A type the column has by name says more than its values.
            found.Add((column.Name, column.Base.Name != null ? column.Base.Name : Of(cells, engine)));
        }
        return found;
    }

    static string Of(List<PreviewCell> cells, MashupEngine engine)
    {
        var kinds = cells.Select(c => c.Kind).Distinct().ToList();
        return kinds switch
        {
            [QueryResult.Text] => TextsOf(cells.Select(c => c.Text.Trim()).Where(t => t.Length > 0).ToList(), engine),
            [QueryResult.Number] => cells.TrueForAll(c => c.Value is double number && Math.Floor(number) == number && Math.Abs(number) < 9e18) ? "Int64.Type" : "type number",
            [QueryResult.Logical] => "type logical",
            [QueryResult.Date] => "type date",
            [QueryResult.DateTime] => "type datetime",
            [QueryResult.DateTimeZone] => "type datetimezone",
            [QueryResult.Time] => "type time",
            [QueryResult.Duration] => "type duration",
            _ => "type any",
        };
    }

    /// <summary>The type all of some texts can be turned into; texts where there is none.</summary>
    static string TextsOf(List<string> texts, MashupEngine engine)
    {
        if (texts.Count == 0)
            return "type text";
        string? type = null;
        foreach (var text in texts)
        {
            if (Sort(text, engine) is not { } sort)
                return "type text";
            type = type == null || type == sort ? sort : Common(type, sort);
            if (type == null)
                return "type text";
        }
        return type!;

        // A whole number among others is one of them, and a day among days with a time.
        static string? Common(string a, string b) => (a, b) switch
        {
            ("Int64.Type", "type number") or ("type number", "Int64.Type") => "type number",
            ("Int64.Type" or "type number", "Currency.Type") or ("Currency.Type", "Int64.Type" or "type number") => "Currency.Type",
            ("type date", "type datetime") or ("type datetime", "type date") => "type datetime",
            _ => null,
        };
    }

    /// <summary>What a text says, read as the region writes it; null for a text alone.</summary>
    static string? Sort(string text, MashupEngine engine)
    {
        var culture = engine.Culture;
        if (string.Equals(text, "true", StringComparison.OrdinalIgnoreCase) || string.Equals(text, "false", StringComparison.OrdinalIgnoreCase))
            return "type logical";
        if (text.Any(char.IsAsciiDigit))
        {
            if (text[^1] == '%' && NumberReader.TryRead(text[..^1].TrimEnd(), culture, out _))
                return "Percentage.Type";
            if (NumberReader.TryRead(text, culture, out var number))
            {
                var symbol = culture.Numbers.CurrencySymbol;
                return symbol.Length > 0 && text.Contains(symbol, StringComparison.Ordinal) ? "Currency.Type" : text.AsSpan().IndexOfAny('e', 'E') < 0 && number.TryWhole(out _) && !text.Contains(culture.Numbers.NumberDecimalSeparator, StringComparison.Ordinal) ? "Int64.Type" : "type number";
            }
            try
            {
                return MomentReader.Any(engine, text, culture)?.Kind switch
                {
                    MKind.Date => "type date",
                    MKind.DateTime => "type datetime",
                    MKind.DateTimeZone => "type datetimezone",
                    MKind.Time => "type time",
                    _ => null,
                };
            }
            catch (MException)
            {
                return null;
            }
        }
        return null;
    }
}
