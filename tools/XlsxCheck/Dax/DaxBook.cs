using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>A table of a model as the files in questions/dax/models write it: its columns with their types, its rows.</summary>
public sealed class BookTable(string name)
{
    public string Name { get; } = name;
    public List<(string Name, ModelType Type)> Columns { get; } = [];
    public List<ModelValue[]> Rows { get; } = [];
}

/// <summary>
/// A model written as text (tests/corpus/xlsx/questions/dax/models/*.txt), of which the engine and Excel make the same one:
/// <code>
/// table Net sales: [Item] text, [Amount] currency, [Day] date
/// Bolt | 1.5 | 2024-01-31
/// "" | | 2024-01-31T12:30
/// relate Net sales[Item] -> Items[Item] inactive
/// measure Net sales[Total] = SUM('Net sales'[Amount])
/// </code>
/// A cell with nothing in it is a blank, "" the empty text.
/// </summary>
public sealed class DaxBook
{
    public string Name { get; private init; } = "";
    public List<BookTable> Tables { get; } = [];
    public List<(string FromTable, string From, string ToTable, string To, bool Active)> Relationships { get; } = [];
    public List<(string Table, string Name, string Formula)> Measures { get; } = [];

    /// <summary>A sign of what the model is, by which kept answers know that they belong to it.</summary>
    public string Hash { get; private init; } = "";

    public static string Folder => Path.Combine(Repo.Corpus, "questions", "dax", "models");

    public static DaxBook Read(string name)
    {
        var lines = File.ReadAllLines(Path.Combine(Folder, name + ".txt"));
        var text = string.Join('\n', lines.Where(l => l.Length > 0 && !l.StartsWith('#')));
        var book = new DaxBook { Name = name, Hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..12] };
        BookTable? table = null;
        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            try
            {
                if (line.StartsWith('#') || line.Trim().Length == 0)
                    continue;
                if (line.StartsWith("table ", StringComparison.Ordinal))
                {
                    var colon = line.IndexOf(':');
                    table = new BookTable(line[6..colon].Trim());
                    foreach (var column in line[(colon + 1)..].Split(','))
                    {
                        var close = column.LastIndexOf(']');
                        table.Columns.Add((column[(column.IndexOf('[') + 1)..close], TypeOf(column[(close + 1)..].Trim())));
                    }
                    book.Tables.Add(table);
                }
                else if (line.StartsWith("relate ", StringComparison.Ordinal))
                {
                    var sides = line[7..].Split("->");
                    var inactive = sides[1].EndsWith(" inactive", StringComparison.Ordinal);
                    var (fromTable, from) = Column(sides[0]);
                    var (toTable, to) = Column(inactive ? sides[1][..^9] : sides[1]);
                    book.Relationships.Add((fromTable, from, toTable, to, !inactive));
                }
                else if (line.StartsWith("measure ", StringComparison.Ordinal))
                {
                    var (name1, formula) = Definition(line[8..]);
                    var (home, measure) = Column(name1);
                    book.Measures.Add((home, measure, formula));
                }
                else
                {
                    var cells = line.Split('|');
                    if (table == null || cells.Length != table.Columns.Count)
                        throw new FormatException($"{cells.Length} cells for {table?.Columns.Count} columns");
                    table.Rows.Add([.. cells.Select((c, k) => Value(c.Trim(), table.Columns[k].Type))]);
                }
            }
            catch (Exception e) when (e is FormatException or ArgumentException or OverflowException)
            {
                throw new FormatException($"{name}.txt, line {i + 1}: {e.Message}");
            }
        }
        return book;
    }

    /// <summary>The name before an equals sign that stands behind a bracket, and the formula behind it.</summary>
    public static (string Name, string Formula) Definition(string text)
    {
        var equals = text.IndexOf('=', text.IndexOf(']'));
        return (text[..equals].Trim(), text[(equals + 1)..].Trim());
    }

    /// <summary>Table and column of "Net sales[Item]".</summary>
    public static (string Table, string Column) Column(string text)
    {
        var bracket = text.IndexOf('[');
        return (text[..bracket].Trim(), text.Trim()[(text.TrimStart().IndexOf('[') + 1)..^1]);
    }

    public static ModelType TypeOf(string word) => word switch
    {
        "text" => ModelType.Text,
        "whole" => ModelType.WholeNumber,
        "decimal" => ModelType.DecimalNumber,
        "currency" => ModelType.Currency,
        "date" => ModelType.Date,
        "logical" => ModelType.TrueFalse,
        "binary" => ModelType.Binary,
        _ => throw new FormatException($"No type: {word}"),
    };

    static ModelValue Value(string cell, ModelType type)
    {
        if (cell.Length == 0)
            return ModelValue.Blank;
        return type switch
        {
            ModelType.Text => ModelValue.Of(cell.Length >= 2 && cell[0] == '"' ? cell[1..^1].Replace("\\n", "\n", StringComparison.Ordinal) : cell),
            ModelType.WholeNumber => ModelValue.Of(long.Parse(cell, CultureInfo.InvariantCulture)),
            ModelType.DecimalNumber => ModelValue.Of(double.Parse(cell, CultureInfo.InvariantCulture)),
            ModelType.Currency => ModelValue.OfMoney((long)(decimal.Parse(cell, CultureInfo.InvariantCulture) * 10000m)),
            ModelType.Date => ModelValue.OfDate((DateTime.Parse(cell, CultureInfo.InvariantCulture, DateTimeStyles.None) - Origin).TotalDays),
            ModelType.TrueFalse => ModelValue.Of(bool.Parse(cell)),
            _ => ModelValue.Of(Convert.FromHexString(cell)),
        };
    }

    public static readonly DateTime Origin = new(1899, 12, 30);

    /// <summary>The model as the engine has it.</summary>
    public DataModel Build()
    {
        // The Excel that is asked is a German one, and so are its models.
        var model = new DataModel { Language = 1031 };
        foreach (var table in Tables)
        {
            var made = model.AddTable(table.Name);
            for (var c = 0; c < table.Columns.Count; c++)
            {
                var column = c;
                made.AddColumn(table.Columns[c].Name, ModelData.From(table.Columns[c].Type, table.Rows.Select(r => r[column])));
            }
        }
        foreach (var (fromTable, from, toTable, to, active) in Relationships)
            model.Relate(model[fromTable]![from]!, model[toTable]![to]!, active);
        foreach (var (table, name, formula) in Measures)
            model[table]!.AddMeasure(name, formula);
        return model;
    }

    /// <summary>A table as a formula of Power Query, which gives its columns their types.</summary>
    public static string Mashup(BookTable table)
    {
        var text = new StringBuilder("#table(type table [");
        text.AppendJoin(", ", table.Columns.Select(c => $"#\"{c.Name.Replace("\"", "\"\"", StringComparison.Ordinal)}\" = {MashupType(c.Type)}"));
        text.Append("], {");
        text.AppendJoin(",\n", table.Rows.Select(r => "{" + string.Join(",", r.Select(Literal)) + "}"));
        return text.Append("})").ToString();
    }

    static string MashupType(ModelType type) => type switch
    {
        ModelType.Text => "text",
        ModelType.WholeNumber => "Int64.Type",
        ModelType.DecimalNumber => "number",
        ModelType.Currency => "Currency.Type",
        ModelType.Date => "datetime",
        ModelType.TrueFalse => "logical",
        _ => "binary",
    };

    static string Literal(ModelValue value)
    {
        if (value.IsBlank)
            return "null";
        switch (value.Type)
        {
            case ModelType.Text:
                return "\"" + value.Text.Replace("\"", "\"\"", StringComparison.Ordinal).Replace("#(", "#(#)(", StringComparison.Ordinal).Replace("\n", "#(lf)", StringComparison.Ordinal) + "\"";
            case ModelType.WholeNumber:
                return value.Whole.ToString(CultureInfo.InvariantCulture);
            case ModelType.DecimalNumber:
                return value.Number.ToString("R", CultureInfo.InvariantCulture);
            case ModelType.Currency:
                return (value.Whole / 10000m).ToString(CultureInfo.InvariantCulture);
            case ModelType.Date:
                var at = Origin.AddDays(value.Number);
                return $"#datetime({at.Year},{at.Month},{at.Day},{at.Hour},{at.Minute},{at.Second})";
            case ModelType.TrueFalse:
                return value.Logical ? "true" : "false";
            default:
                return "#binary({" + string.Join(",", value.Bytes) + "})";
        }
    }
}
