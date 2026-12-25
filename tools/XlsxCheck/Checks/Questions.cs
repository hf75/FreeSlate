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
    /// <summary>A number format in the notation of Excel's own language ("0,00", "TT.MM.JJJJ").</summary>
    LocalFormat,
    /// <summary>The width of the cell's column, in characters of the default font.</summary>
    Width,
    /// <summary>The cell's font: its name and its size in points, bold or italic where the line says so.</summary>
    Font,
    /// <summary>The workbook the lines work on, in place of a new one: a file next to the questions.</summary>
    Book,
    /// <summary>The zoom of the sheet's window in percent: what a narrow cell shows depends on it.</summary>
    Zoom,
    /// <summary>Iterative calculation: "100 0.001" (the most iterations, the largest change) turns it on, "off" off.</summary>
    Iterate,
    /// <summary>The sheet's formulas calculated by the rules of Lotus 1-2-3: "on" or "off".</summary>
    Lotus,
    /// <summary>The version of Excel's ways the workbook is calculated by: 1 or 2.</summary>
    Compatibility,
    /// <summary>When formulas are calculated: "each" (what changed, after every line) or "manual" (a formula as it is entered, nothing else).</summary>
    Calculation,
    /// <summary>How the cell's content lies in it: its horizontal alignment, an indent, shrunk to fit, wrapped, turned.</summary>
    Align,
    /// <summary>The cells of the range become one cell.</summary>
    Merge,
    /// <summary>The height of the cell's row in points.</summary>
    Height,
    /// <summary>The cell is not locked: a protected sheet lets it be changed.</summary>
    Unlocked,
    /// <summary>Rows hidden (by hand, not by a filter): "3:5" in the target.</summary>
    Hide,
    /// <summary>A data table over the range (what-if analysis): the row input cell and the column input cell, "A1,B1", ",B1" or "A1,".</summary>
    DataTable,
    /// <summary>Goal seek (what-if analysis): the formula's cell reaches the value by changing the cell named in the text.</summary>
    GoalSeek,
    /// <summary>The range or the table sorted (see <see cref="SortLine"/>).</summary>
    Sort,
    /// <summary>The range's or the table's AutoFilter turned on or set for a column (see <see cref="FilterLine"/>).</summary>
    Filter,
    /// <summary>The sheet's (or a table's) filter shows all rows again.</summary>
    ShowAll,
    /// <summary>The sheet's (or a table's) filter applied anew to the cells as they are.</summary>
    Reapply,
    /// <summary>The sheet's (or a table's) AutoFilter turned off.</summary>
    Unfilter,
    /// <summary>The range filtered by a criteria range (see <see cref="AdvancedLine"/>).</summary>
    Advanced,
    /// <summary>Another operation on the range: filled, replaced, its duplicates taken out (see <see cref="OperationLine"/>).</summary>
    Operation,
    /// <summary>A line of the scripts of questions/make done on the sheet: "make condition A1:A9 duplicate fill=#FFFF00".</summary>
    Make,
}

public enum QuestionMode
{
    /// <summary>A formula as today's Excel takes it: a result of several values spills.</summary>
    Dynamic,
    /// <summary>A formula as files of older versions hold it: a range where one value is expected gives the cell in the formula's row or column.</summary>
    Legacy,
    /// <summary>An array formula entered for a range.</summary>
    Array,
    /// <summary>No formula: what a cell holds and shows as the lines before left it.</summary>
    Show,
    /// <summary>No formula: what the cells of a range hold (values, formulas, number formats, colors, notes, links).</summary>
    Cells,
    /// <summary>No formula: the markup of the sheet's filter and sort as Excel saves it, its hidden rows and its tables'.</summary>
    Markup,
    /// <summary>No formula: the parts of the sheet's tables as Excel saves them.</summary>
    Tables,
    /// <summary>No formula: where Excel leads from a cell or range (see <see cref="PlaceLine"/>).</summary>
    Place,
    /// <summary>No formula: how the cells of a range are shown, conditional formats and table styles with them (Range.DisplayFormat).</summary>
    Looks,
}

/// <summary>
/// How a cell's content lies in it, as an align line says it: "right", "left indent 2", "general shrink", "center wrap",
/// "general rotate 45", "general stacked" (the letters one below the other).
/// </summary>
public sealed record Alignment(string Horizontal, int Indent, bool Shrink, bool Wrap, int Rotate, bool Stacked)
{
    public static readonly string[] Kinds = ["general", "left", "center", "right", "fill", "justify", "across", "distributed"];

    public static Alignment? Read(string text)
    {
        var words = text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        if (words.Length == 0 || Array.IndexOf(Kinds, words[0]) < 0)
            return null;
        var result = new Alignment(words[0], 0, false, false, 0, false);
        for (var i = 1; i < words.Length; i++)
        {
            switch (words[i])
            {
                case "shrink":
                    result = result with { Shrink = true };
                    break;
                case "wrap":
                    result = result with { Wrap = true };
                    break;
                case "stacked":
                    result = result with { Stacked = true };
                    break;
                case "indent" when i + 1 < words.Length && int.TryParse(words[i + 1], NumberStyles.None, CultureInfo.InvariantCulture, out var indent) && indent <= 250:
                    result = result with { Indent = indent };
                    i++;
                    break;
                case "rotate" when i + 1 < words.Length && int.TryParse(words[i + 1], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var degrees) && degrees is >= -90 and <= 90:
                    result = result with { Rotate = degrees };
                    i++;
                    break;
                default:
                    return null;
            }
        }
        return result;
    }

    /// <summary>The alignment as an align line writes it; "general" for a cell nobody aligned.</summary>
    public override string ToString() =>
        Horizontal + (Indent > 0 ? " indent " + Indent.ToString(CultureInfo.InvariantCulture) : "") + (Shrink ? " shrink" : "") + (Wrap ? " wrap" : "")
        + (Rotate != 0 ? " rotate " + Rotate.ToString(CultureInfo.InvariantCulture) : "") + (Stacked ? " stacked" : "");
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

    /// <summary>A format Excel may refuse: the cell then stays as it was, and a question about it says so.</summary>
    public bool Try;

    /// <summary>A font step asks for the bold or the italic face.</summary>
    public bool Bold, Italic;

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

    [GeneratedRegex(@"^\?show\s+(\S+)$")]
    private static partial Regex ShowLine();

    /// <summary>What stands in a formula for the folder of the file with the questions: the files it reads lie there.</summary>
    public const string Files = "{files}";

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
            if (line[0] == '?' && ShowLine().Match(line) is { Success: true } show)
            {
                (step.Kind, step.Mode, step.Target) = (StepKind.Question, QuestionMode.Show, show.Groups[1].Value);
                if (!CellOrRange().IsMatch(step.Target) || step.Target.Contains(':'))
                    throw new FormatException($"Line {number}: '{step.Target}' is no cell.");
            }
            else if (Looking(line, step, number) || Sorting(line, step, number))
            {
            }
            else if (line[0] == '?')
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
            else if (Keyword(line, "book") is { } file)
            {
                if (questions.Steps.Count > 0)
                    throw new FormatException($"Line {number}: the workbook to work on is named first.");
                (step.Kind, step.Text) = (StepKind.Book, file);
            }
            else if (Keyword(line, "zoom") is { } zoom)
            {
                if (!double.TryParse(zoom, NumberStyles.Float, CultureInfo.InvariantCulture, out var percent) || percent is < 10 or > 400)
                    throw new FormatException($"Line {number}: a window is zoomed to 10 to 400 percent.");
                (step.Kind, step.Text, step.Value) = (StepKind.Zoom, zoom, percent);
            }
            else if (Keyword(line, "iterate") is { } iterate)
            {
                var parts = iterate.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                if (!(parts is ["off"] || parts.Length == 2 && int.TryParse(parts[0], CultureInfo.InvariantCulture, out var most) && most is >= 1 and <= 32767
                      && double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out var change) && change >= 0))
                    throw new FormatException($"Line {number}: iterative calculation is 'iterate 100 0.001' (the most iterations, the largest change) or 'iterate off'.");
                (step.Kind, step.Text) = (StepKind.Iterate, string.Join(' ', parts));
            }
            else if (Keyword(line, "lotus") is { } lotus)
            {
                if (lotus is not ("on" or "off"))
                    throw new FormatException($"Line {number}: the rules of Lotus 1-2-3 are 'lotus on' or 'lotus off'.");
                (step.Kind, step.Text) = (StepKind.Lotus, lotus);
            }
            else if (Keyword(line, "compatibility") is { } version)
            {
                if (version is not ("1" or "2"))
                    throw new FormatException($"Line {number}: the version of Excel's ways is 'compatibility 1' or 'compatibility 2'.");
                (step.Kind, step.Text) = (StepKind.Compatibility, version);
            }
            else if (Keyword(line, "calculation") is { } when)
            {
                if (when is not ("each" or "manual"))
                    throw new FormatException($"Line {number}: formulas are calculated by 'calculation each' or 'calculation manual'.");
                (step.Kind, step.Text) = (StepKind.Calculation, when);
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
            else if (Keyword(line, "hide") is { } columns && ColumnSpan().Match(columns) is { Success: true } span)
                (step.Kind, step.Target) = (StepKind.Hide, span.Groups[1].Value + ":" + (span.Groups[2].Success ? span.Groups[2] : span.Groups[1]).Value);
            else if (Keyword(line, "hide") is { } hidden)
            {
                // Rows of the sheet, "3:5" or "4": the target is always "first:last".
                var parts = hidden.Split(':');
                if (parts.Length > 2 || !parts.All(p => int.TryParse(p, NumberStyles.None, CultureInfo.InvariantCulture, out var row) && row is >= 1 and <= 1000)
                    || int.Parse(parts[0], CultureInfo.InvariantCulture) > int.Parse(parts[^1], CultureInfo.InvariantCulture))
                    throw new FormatException($"Line {number}: rows are hidden as 'hide 3:5' or 'hide 4', rows 1 to 1000.");
                (step.Kind, step.Target) = (StepKind.Hide, parts[0] + ":" + parts[^1]);
            }
            else
            {
                var space = line.IndexOf(' ');
                var target = space < 0 ? line : line[..space];
                if (!CellOrRange().IsMatch(target))
                    throw new FormatException($"Line {number}: '{target}' is no cell, and no keyword (book, sheet, zoom, name, table, hide, ?).");
                step.Target = target;
                var rest = line[(space < 0 ? line.Length : space)..].TrimStart();
                if (Keyword(rest, "format") is { } format)
                    (step.Kind, step.Text) = (StepKind.Format, format);
                else if (Keyword(rest, "tryformat") is { } tried)
                    (step.Kind, step.Text, step.Try) = (StepKind.Format, tried, true);
                else if (Keyword(rest, "localformat") is { } local)
                    (step.Kind, step.Text) = (StepKind.LocalFormat, local);
                else if (Keyword(rest, "trylocalformat") is { } triedLocal)
                    (step.Kind, step.Text, step.Try) = (StepKind.LocalFormat, triedLocal, true);
                else if (Keyword(rest, "width") is { } width)
                {
                    if (!double.TryParse(width, NumberStyles.Float, CultureInfo.InvariantCulture, out var characters) || characters is < 0 or > 255)
                        throw new FormatException($"Line {number}: a column is 0 to 255 characters wide.");
                    (step.Kind, step.Text, step.Value) = (StepKind.Width, width, characters);
                }
                else if (Keyword(rest, "align") is { } align)
                {
                    if (Alignment.Read(align) == null)
                        throw new FormatException($"Line {number}: an alignment is general, left, center, right, fill, justify, across or distributed, with 'indent 2', 'shrink', 'wrap', 'rotate 45' or 'stacked' after it where it is.");
                    (step.Kind, step.Text) = (StepKind.Align, align);
                }
                else if (rest == "merge")
                    step.Kind = StepKind.Merge;
                else if (Keyword(rest, "datatable") is { } inputs)
                {
                    var parts = inputs.Split(',');
                    if (parts.Length != 2 || !step.Target.Contains(':') || parts.All(p => p.Trim().Length == 0)
                        || parts.Any(p => p.Trim().Length > 0 && (!CellOrRange().IsMatch(p.Trim()) || p.Contains(':'))))
                        throw new FormatException($"Line {number}: a data table is 'B3:E8 datatable A1,B1', with ',B1' or 'A1,' for one input cell.");
                    (step.Kind, step.Text) = (StepKind.DataTable, parts[0].Trim() + "," + parts[1].Trim());
                }
                else if (Keyword(rest, "goalseek") is { } seek)
                {
                    // "B1 goalseek 2 A1": B1's formula is to give 2, A1 changes.
                    var parts = seek.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length != 2 || step.Target.Contains(':') || !double.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out var goal)
                        || !CellOrRange().IsMatch(parts[1]) || parts[1].Contains(':'))
                        throw new FormatException($"Line {number}: goal seek is 'B1 goalseek 2 A1': the formula's cell, the value it is to give, the cell that changes.");
                    (step.Kind, step.Value, step.Text) = (StepKind.GoalSeek, goal, parts[1]);
                }
                else if (rest == "unlocked")
                    step.Kind = StepKind.Unlocked;
                else if (Keyword(rest, "height") is { } height)
                {
                    if (!double.TryParse(height, NumberStyles.Float, CultureInfo.InvariantCulture, out var points) || points is < 0 or > 409)
                        throw new FormatException($"Line {number}: a row is 0 to 409 points high.");
                    (step.Kind, step.Text, step.Value) = (StepKind.Height, height, points);
                }
                else if (Keyword(rest, "font") is { } font)
                {
                    // 'bold' and 'italic' may follow the size.
                    for (var more = true; more;)
                    {
                        more = false;
                        if (font.EndsWith(" bold", StringComparison.OrdinalIgnoreCase))
                            (step.Bold, font, more) = (true, font[..^5].TrimEnd(), true);
                        else if (font.EndsWith(" italic", StringComparison.OrdinalIgnoreCase))
                            (step.Italic, font, more) = (true, font[..^7].TrimEnd(), true);
                    }
                    var last = font.LastIndexOf(' ');
                    if (last <= 0 || !double.TryParse(font[(last + 1)..], NumberStyles.Float, CultureInfo.InvariantCulture, out var size) || size is < 1 or > 409)
                        throw new FormatException($"Line {number}: a font is its name and its size, 'A1 font Arial 10', with 'bold' or 'italic' after it where it is.");
                    (step.Kind, step.Text, step.Value) = (StepKind.Font, font[..last].Trim(), size);
                }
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
                    throw new FormatException($"Line {number}: after the cell comes '= content', 'format code', 'localformat code', 'width characters' or 'font name size'.");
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
