using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Model;

namespace XlsxCheck.Dax;

/// <summary>
/// An answer on one line, as the files beside the questions keep it: the value of a question for one ("whole 2", "text \"a\"", "date ~" for a
/// blank), the table of a question for one ("{T[Int]:whole, [x]:text} 1; "a" | ~; "b""), or the kind of error: "error formula" where the
/// question cannot be asked at all, "error value" where calculating it fails.
/// </summary>
public static class DaxAnswer
{
    /// <summary>The most rows an answer keeps; the number of rows is kept for longer ones.</summary>
    public const int Longest = 400;

    public static string Text(string text)
    {
        var writer = new StringBuilder("\"");
        foreach (var c in text)
        {
            switch (c)
            {
                case '"': writer.Append("\\\""); break;
                case '\\': writer.Append("\\\\"); break;
                case '\n': writer.Append("\\n"); break;
                case '\r': writer.Append("\\r"); break;
                case '\t': writer.Append("\\t"); break;
                default:
                    if (c < ' ')
                        writer.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                    else
                        writer.Append(c);
                    break;
            }
        }
        return writer.Append('"').ToString();
    }

    public static string Number(double number) =>
        double.IsNaN(number) ? "nan" : double.IsInfinity(number) ? number > 0 ? "inf" : "-inf" : number.ToString("R", CultureInfo.InvariantCulture);

    public static string Date(DateTime date) =>
        date.ToString(date.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : date.Millisecond == 0 ? "yyyy-MM-ddTHH:mm:ss" : "yyyy-MM-ddTHH:mm:ss.fff", CultureInfo.InvariantCulture);

    /// <summary>A value of a column of a type; in a column of values of several types ("variant") with a letter for its own.</summary>
    public static string Value(ModelValue value, bool variant)
    {
        if (value.IsBlank)
            return "~";
        var (letter, text) = value.Type switch
        {
            ModelType.Text => ("", Text(value.Text)),
            ModelType.WholeNumber => ("w", value.Whole.ToString(CultureInfo.InvariantCulture)),
            ModelType.DecimalNumber => ("d", Number(value.Number)),
            ModelType.Currency => ("w", (value.Whole / 10000m).ToString(CultureInfo.InvariantCulture)),
            ModelType.Date => ("t", value.Number is >= -657434 and < 2958466 ? Date(DaxBook.Origin.AddTicks((long)Math.Round(value.Number * 86400000) * 10000)) : "days" + Number(value.Number)),
            ModelType.TrueFalse => ("", value.Logical ? "TRUE" : "FALSE"),
            _ => ("", "#" + Convert.ToHexString(value.Bytes)),
        };
        return variant ? letter + text : text;
    }

    public static string TypeName(ModelType? type) => type switch
    {
        ModelType.Text => "text",
        ModelType.WholeNumber => "whole",
        ModelType.DecimalNumber => "decimal",
        ModelType.Currency => "currency",
        ModelType.Date => "date",
        ModelType.TrueFalse => "logical",
        ModelType.Binary => "binary",
        _ => "variant",
    };

    /// <summary>The line of an answer from its columns ("[v]:whole") and rows of written values.</summary>
    public static string Line(bool scalar, IReadOnlyList<string> columns, IReadOnlyList<string[]> rows, int count)
    {
        if (scalar && columns.Count == 1 && count == 1)
            return columns[0][(columns[0].LastIndexOf(':') + 1)..] + " " + rows[0][0];
        var text = new StringBuilder("{").AppendJoin(", ", columns).Append('}');
        if (count > rows.Count)
            text.Append(" (").Append(count).Append(" rows)");
        for (var r = 0; r < rows.Count; r++)
            text.Append(r == 0 ? " " : " | ").AppendJoin("; ", rows[r]);
        return text.ToString();
    }

    /// <summary>Takes a table's line apart: its columns, how many rows it had, and the rows kept.</summary>
    public static (List<string> Columns, int Count, List<string[]> Rows) Parse(string line)
    {
        if (!line.StartsWith('{'))
        {
            var space = line.IndexOf(' ');
            return (["[v]:" + line[..space]], 1, [[line[(space + 1)..]]]);
        }
        // Names of columns may hold any character but these answers are ours: a type stands behind the last colon of each.
        var close = line.IndexOf("} ", StringComparison.Ordinal);
        var head = close < 0 ? line[1..^1] : line[1..close];
        var columns = head.Length == 0 ? [] : head.Split(", ").ToList();
        var rest = close < 0 ? "" : line[(close + 2)..];
        var count = -1;
        if (rest.StartsWith('('))
        {
            count = int.Parse(rest[1..rest.IndexOf(' ')], CultureInfo.InvariantCulture);
            rest = rest[(rest.IndexOf(')') + 1)..].Trim();
        }
        var rows = new List<string[]>();
        if (rest.Length > 0)
        {
            var (row, cell, quoted) = (new List<string>(), new StringBuilder(), false);
            for (var i = 0; i < rest.Length; i++)
            {
                var c = rest[i];
                if (quoted)
                {
                    cell.Append(c);
                    if (c == '\\')
                        cell.Append(rest[++i]);
                    else if (c == '"')
                        quoted = false;
                }
                else if (c == '"')
                {
                    cell.Append(c);
                    quoted = true;
                }
                else if (c == ';')
                {
                    row.Add(cell.ToString().Trim());
                    cell.Clear();
                }
                else if (c == '|')
                {
                    row.Add(cell.ToString().Trim());
                    cell.Clear();
                    rows.Add([.. row]);
                    row.Clear();
                }
                else
                {
                    cell.Append(c);
                }
            }
            row.Add(cell.ToString().Trim());
            rows.Add([.. row]);
        }
        return (columns, count < 0 ? rows.Count : count, rows);
    }
}
