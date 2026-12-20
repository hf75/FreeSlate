using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

public enum StepKind
{
    Sheet, Value, Block, Formula, LegacyFormula, ArrayFormula, Format, Name, Table, Question,
}

public enum QuestionMode
{
    /// <summary>A formula as today's Excel takes it: a result of several values spills.</summary>
    Dynamic,
    /// <summary>A formula as files of older versions hold it: a range where one value is expected gives the cell in the formula's row or column.</summary>
    Legacy,
    /// <summary>An array formula entered for a range.</summary>
    Array,
}

/// <summary>A line of a questions file: something put into the workbook, or a question.</summary>
public sealed class Step
{
    public int Line;
    public StepKind Kind;

    /// <summary>The sheet the line works on.</summary>
    public string Sheet = "";

    /// <summary>The cell or range (A1 notation), or the name of a defined name or a table.</summary>
    public string Target = "";

    /// <summary>A constant: a double, a string, a bool or a CellError.</summary>
    public object? Value;

    /// <summary>A block of constants, row by row; null leaves a cell empty.</summary>
    public object?[][]? Block;

    /// <summary>A formula (with its equals sign), a number format, what a name refers to, a table's range.</summary>
    public string Text = "";

    /// <summary>A name of the sheet, not of the workbook.</summary>
    public bool Local;

    public QuestionMode Mode;

    /// <summary>The line as it was written.</summary>
    public string Source = "";
}

/// <summary>
/// A questions file read into its steps (see tests/corpus/xlsx/questions/README.md for the format). Both sides run
/// the same steps: Excel through the oracle, the engine through the check `functions`.
/// </summary>
public sealed partial class Questions
{
    public readonly List<Step> Steps = [];

    /// <summary>The questions among the steps, in order.</summary>
    public List<Step> Asked => Steps.Where(s => s.Kind == StepKind.Question).ToList();

    /// <summary>What tells whether answers belong to these questions: a hash of the lines that say something.</summary>
    public string Hash = "";

    /// <summary>Where questions without a place of their own stand: far right, below the data, each with room for a result that spills.</summary>
    public const int FirstRow = 1001, RowStep = 200;
    public const string Column = "ZZ";

    public static string? AnswersOf(string file) => Path.ChangeExtension(file, ".json");

    /// <summary>The hash an answers file names in its first line; null where it has none.</summary>
    public static string? HashOf(string answers)
    {
        try
        {
            using var reader = new StreamReader(answers);
            var head = reader.ReadLine();
            if (head == null)
                return null;
            using var json = JsonDocument.Parse(head);
            return json.RootElement.TryGetProperty("hash", out var hash) ? hash.GetString() : null;
        }
        catch (Exception e) when (e is IOException or JsonException)
        {
            return null;
        }
    }

    [GeneratedRegex(@"^\$?[A-Za-z]{1,3}\$?[0-9]+(:\$?[A-Za-z]{1,3}\$?[0-9]+)?$")]
    private static partial Regex CellOrRange();

    [GeneratedRegex(@"^\?(legacy|array)?(@(\S+))?\s+(=.*)$")]
    private static partial Regex QuestionLine();

    /// <exception cref="FormatException">A line is not understood.</exception>
    public static Questions Parse(IEnumerable<string> lines)
    {
        var questions = new Questions();
        var sheet = "Sheet1";
        var (number, asked) = (0, 0);
        var said = new StringBuilder();
        foreach (var raw in lines)
        {
            number++;
            var line = raw.Trim();
            if (line.Length == 0 || line[0] == '#' && !CellErrors.TryParse(line, out _))
                continue;
            said.Append(line).Append('\n');
            var step = new Step { Line = number, Sheet = sheet, Source = line };
            if (line[0] == '?')
            {
                var match = QuestionLine().Match(line);
                if (!match.Success)
                    throw new FormatException($"Line {number}: a question reads '? =formula', '?legacy =formula', '?@B2 =formula' or '?array@B2:C3 =formula'.");
                step.Kind = StepKind.Question;
                step.Mode = match.Groups[1].Value switch { "legacy" => QuestionMode.Legacy, "array" => QuestionMode.Array, _ => QuestionMode.Dynamic };
                step.Text = match.Groups[4].Value;
                if (match.Groups[3].Success)
                    step.Target = match.Groups[3].Value;
                else if (step.Mode == QuestionMode.Array)
                    throw new FormatException($"Line {number}: an array formula needs its range, '?array@B2:C3 =formula'.");
                else
                    step.Target = Column + (FirstRow + RowStep * asked++).ToString(CultureInfo.InvariantCulture);
                if (!CellOrRange().IsMatch(step.Target))
                    throw new FormatException($"Line {number}: '{step.Target}' is no cell.");
            }
            else if (Keyword(line, "sheet") is { } name)
            {
                step.Kind = StepKind.Sheet;
                step.Sheet = sheet = name;
            }
            else if (Keyword(line, "name") is { } definition)
            {
                var (left, right) = Split(definition, number);
                step.Kind = StepKind.Name;
                var bang = left.LastIndexOf('!');
                if (bang > 0)
                {
                    (step.Local, step.Sheet, left) = (true, left[..bang].Trim('\''), left[(bang + 1)..]);
                }
                (step.Target, step.Text) = (left, right);
            }
            else if (Keyword(line, "table") is { } table)
            {
                var (left, right) = Split(table, number);
                (step.Kind, step.Target, step.Text) = (StepKind.Table, left, right);
            }
            else
            {
                var space = line.IndexOf(' ');
                var target = space < 0 ? line : line[..space];
                if (!CellOrRange().IsMatch(target))
                    throw new FormatException($"Line {number}: '{target}' is no cell, and no keyword (sheet, name, table, ?).");
                step.Target = target;
                var rest = line[(space < 0 ? line.Length : space)..].TrimStart();
                if (Keyword(rest, "format") is { } format)
                    (step.Kind, step.Text) = (StepKind.Format, format);
                else if (rest.StartsWith('='))
                {
                    var content = rest[1..].TrimStart();
                    if (content.StartsWith('='))
                        (step.Kind, step.Text) = (StepKind.Formula, content);
                    else if (Keyword(content, "legacy") is { } legacy && legacy.StartsWith('='))
                        (step.Kind, step.Text) = (StepKind.LegacyFormula, legacy);
                    else if (Keyword(content, "array") is { } array && array.StartsWith('='))
                        (step.Kind, step.Text) = (StepKind.ArrayFormula, array);
                    else if (content.StartsWith('['))
                    {
                        step.Kind = StepKind.Block;
                        try
                        {
                            using var json = JsonDocument.Parse(content);
                            step.Block = json.RootElement.EnumerateArray()
                                .Select(row => row.ValueKind == JsonValueKind.Array ? row.EnumerateArray().Select(Constant).ToArray() : [Constant(row)]).ToArray();
                        }
                        catch (Exception e) when (e is JsonException or InvalidOperationException)
                        {
                            throw new FormatException($"Line {number}: the block is no JSON array of rows: {e.Message}");
                        }
                    }
                    else
                    {
                        step.Kind = StepKind.Value;
                        step.Value = Constant(content, number);
                    }
                }
                else
                    throw new FormatException($"Line {number}: after the cell comes '= content' or 'format code'.");
            }
            questions.Steps.Add(step);
        }
        questions.Hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(said.ToString())))[..16].ToLowerInvariant();
        return questions;
    }

    /// <summary>What follows a keyword and a blank, null where the line does not begin with the keyword.</summary>
    static string? Keyword(string line, string keyword) =>
        line.Length > keyword.Length && line.StartsWith(keyword, StringComparison.Ordinal) && line[keyword.Length] == ' ' ? line[(keyword.Length + 1)..].Trim() : null;

    static (string Left, string Right) Split(string text, int line)
    {
        var at = text.IndexOf(" = ", StringComparison.Ordinal);
        if (at < 0)
            throw new FormatException($"Line {line}: ' = ' is missing.");
        return (text[..at].Trim(), text[(at + 3)..].Trim());
    }

    /// <summary>A constant as a line writes it: a number, a text between quotes (JSON), TRUE or FALSE, an error value.</summary>
    static object Constant(string text, int line)
    {
        if (text.StartsWith('"'))
        {
            try
            {
                return JsonSerializer.Deserialize(text, QuestionsJson.Default.String) ?? "";
            }
            catch (JsonException)
            {
                throw new FormatException($"Line {line}: the text is no JSON string.");
            }
        }
        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
            return true;
        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return false;
        if (CellErrors.TryParse(text, out var error))
            return error;
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return number;
        throw new FormatException($"Line {line}: '{text}' is no number, text between quotes, TRUE, FALSE or error value; a formula begins with '='.");
    }

    static object? Constant(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.Number => element.GetDouble(),
        JsonValueKind.String when element.GetString() is { } text && text.StartsWith('#') && CellErrors.TryParse(text, out var error) => error,
        JsonValueKind.String => element.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null => null,
        _ => throw new InvalidOperationException("a block holds numbers, texts, true, false and null"),
    };
}

[System.Text.Json.Serialization.JsonSerializable(typeof(string))]
internal sealed partial class QuestionsJson : System.Text.Json.Serialization.JsonSerializerContext;
