using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Model;

/// <summary>
/// What there is to say about a data model, a line for each thing: tables, columns, measures, hierarchies, relationships, and the
/// values. Excel's answers are told in the same lines, so that two lists tell what is different.
/// </summary>
static class ModelFacts
{
    static readonly CultureInfo Plain = CultureInfo.InvariantCulture;

    /// <summary>Tables of up to so many rows are told row by row as well.</summary>
    public const int Told = 40;

    public static List<string> Of(DataModel model)
    {
        var facts = new List<string>();
        foreach (var table in model.Tables)
        {
            facts.Add(Table(table.Name, table.Rows, table.Hidden, table.Description, table.DateColumn?.Name, table.Formula));
            foreach (var column in table.Columns)
                facts.Add(Column(table.Name, column.Name, column.Type, column.Format, column.Hidden, column.Category, column.SortBy?.Name, column.Description, column.Formula));
            foreach (var measure in table.Measures)
                facts.Add(Measure(table.Name, measure.Name, measure.Format, measure.Hidden, measure.Description, measure.Formula));
            foreach (var measure in table.Measures)
            {
                if (measure.Kpi is { } kpi)
                    facts.Add(Kpi(table.Name, measure.Name, kpi.Target, kpi.Status, kpi.Trend, kpi.StatusPicture, kpi.TrendPicture));
            }
            foreach (var hierarchy in table.Hierarchies)
                facts.Add(Hierarchy(table.Name, hierarchy.Name, hierarchy.Hidden, hierarchy.Description, hierarchy.Levels.Select(l => (l.Name, l.Column.Name))));
        }
        foreach (var relationship in model.Relationships)
            facts.Add(Relationship(relationship.From.ToString(), relationship.To.ToString(), relationship.Active));
        foreach (var table in model.Tables)
        {
            var rows = new ModelRows(table.Name, [.. table.Columns.Select(c => c.Name)]);
            var data = table.Columns.Select(c => c.Data).ToArray();
            // The text of a value is made once, however many rows have it.
            var texts = data.Select(d => d.Distinct.ToArray().Select(Text).ToArray()).ToArray();
            var cells = new string[data.Length];
            for (var row = 0; row < table.Rows; row++)
            {
                for (var column = 0; column < data.Length; column++)
                    cells[column] = texts[column][data[column].Codes[row]];
                rows.Add(cells);
            }
            facts.AddRange(rows.Facts());
        }
        return facts;
    }

    public static string Table(string name, int rows, bool hidden, string description, string? dates, string? formula = null) =>
        $"table {name}: {rows.ToString(Plain)} rows" + Rest(("hidden", hidden ? "" : null), ("dates", dates), ("about", Some(description)), ("=", formula));

    public static string Column(string table, string name, ModelType type, string format, bool hidden, string category, string? sortBy, string description, string? formula) =>
        $"column {table}[{name}]: {type}" + Rest(("format", Some(format)), ("hidden", hidden ? "" : null), ("category", Some(category)), ("sorted by", sortBy), ("about", Some(description)), ("=", formula));

    public static string Measure(string table, string name, string format, bool hidden, string description, string formula) =>
        $"measure {table}[{name}]" + Rest(("format", Some(format)), ("hidden", hidden ? "" : null), ("about", Some(description)), ("=", formula));

    public static string Kpi(string table, string name, string target, string status, string trend, string statusPicture, string trendPicture) =>
        $"kpi {table}[{name}]" + Rest(("target", Some(target)), ("status", Some(status)), ("trend", Some(trend)), ("shown as", Some(statusPicture)), ("trend shown as", Some(trendPicture)));

    public static string Hierarchy(string table, string name, bool hidden, string description, IEnumerable<(string Name, string Column)> levels) =>
        $"hierarchy {table}[{name}]: " + string.Join(" > ", levels.Select(l => l.Name == l.Column ? l.Name : $"{l.Name} ({l.Column})")) + Rest(("hidden", hidden ? "" : null), ("about", Some(description)));

    public static string Relationship(string from, string to, bool active) => $"relationship {from} -> {to}" + (active ? "" : "; inactive");

    static string? Some(string text) => text.Length == 0 ? null : text;

    static string Rest(params ReadOnlySpan<(string What, string? Text)> parts)
    {
        var result = new StringBuilder();
        foreach (var (what, text) in parts)
        {
            if (text != null)
                result.Append("; ").Append(what).Append(text.Length > 0 ? " " : "").Append(Line(text));
        }
        return result.ToString();
    }

    static string Line(string text) => text.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\r", "\\r", StringComparison.Ordinal).Replace("\n", "\\n", StringComparison.Ordinal).Replace("\t", "\\t", StringComparison.Ordinal);

    /// <summary>A value as the lines tell it: ~ for a blank, a text in quotation marks, a date with its time.</summary>
    public static string Text(ModelValue value) => value.IsBlank ? "~" : value.Type switch
    {
        ModelType.Text => Text(value.Text),
        ModelType.WholeNumber => value.Whole.ToString(Plain),
        ModelType.Currency => Text(value.Whole / 10000m),
        ModelType.DecimalNumber => Text(value.Number),
        ModelType.Date => Text(DateTime.FromOADate(value.Number)),
        ModelType.TrueFalse => value.Logical ? "true" : "false",
        _ => "x" + Convert.ToHexString(value.Bytes),
    };

    public static string Text(string text) => '"' + Line(text) + '"';
    public static string Text(decimal money) => "$" + money.ToString("0.0000", Plain);
    public static string Text(double number) => number.ToString("R", Plain) is var text && text.AsSpan().IndexOfAnyExcept("-0123456789") < 0 ? text + ".0" : text;
    public static string Text(DateTime time) => time.ToString("yyyy-MM-dd HH:mm:ss.fff", Plain);
}

/// <summary>
/// The rows of a table: few as they are; of all a number made of their texts that does not depend on their order (Excel's engine
/// may sort the rows of a table as it packs best), for the whole rows and for each column.
/// </summary>
sealed class ModelRows(string table, string[] columns)
{
    readonly List<string> told = [];
    readonly ulong[] sums = new ulong[columns.Length];
    ulong sum;
    int count;

    public void Add(ReadOnlySpan<string> cells)
    {
        const ulong prime = 0x100000001B3, start = 0xCBF29CE484222325;
        var row = start;
        for (var i = 0; i < cells.Length; i++)
        {
            var cell = start;
            foreach (var c in cells[i])
                cell = (cell ^ c) * prime;
            sums[i] += cell ^ cell >> 29;
            row = (row ^ cell ^ cell >> 32) * prime;
        }
        sum += row ^ row >> 29;
        if (++count <= ModelFacts.Told)
            told.Add($"row {table}: {string.Join(" | ", cells.ToArray().Select(c => c.Length > 80 ? $"{c[..77]}… ({c.Length})" : c))}");
        else
            told.Clear();
    }

    public IEnumerable<string> Facts()
    {
        for (var i = 0; i < columns.Length; i++)
            yield return $"values {table}[{columns[i]}]: {sums[i]:x16}";
        yield return $"values {table}: {sum:x16}";
        if (count <= ModelFacts.Told)
        {
            told.Sort(StringComparer.Ordinal);
            foreach (var row in told)
                yield return row;
        }
    }
}
