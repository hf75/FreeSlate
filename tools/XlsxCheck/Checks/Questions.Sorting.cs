using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace XlsxCheck.Checks;

// The lines of questions files that sort and filter (see tests/corpus/xlsx/questions/README.md): a range or a table
// sorted, filtered by a column, filtered by a criteria range; the filter shown whole, applied anew, turned off; and
// the questions about the cells and the markup a sort or a filter leaves.
public sealed partial class Questions
{
    [GeneratedRegex(@"^\?cells\s+(\S+)$")]
    private static partial Regex CellsLine();

    /// <summary>Columns, as "C:E" or "C".</summary>
    [GeneratedRegex("^([A-Z]{1,3})(?::([A-Z]{1,3}))?$")]
    private static partial Regex ColumnSpan();

    /// <summary>Whether a line's target is a cell or a range (and not a table's name).</summary>
    public static bool IsRange(string target) => CellOrRange().IsMatch(target);

    /// <summary>A table's name: a letter, an underscore or a backslash first, then letters, digits, points and underscores.</summary>
    [GeneratedRegex(@"^[A-Za-z_\\][A-Za-z0-9_.]*$")]
    private static partial Regex TableName();

    /// <summary>
    /// Reads a line that sorts or filters, or a question about what they left: true where it is one, with the step
    /// filled in.
    /// </summary>
    static bool Sorting(string line, Step step, int number)
    {
        if (line is "?markup" or "?tables")
        {
            (step.Kind, step.Mode) = (StepKind.Question, line == "?tables" ? QuestionMode.Tables : QuestionMode.Markup);
            return true;
        }
        if (line[0] == '?' && CellsLine().Match(line) is { Success: true } cells)
        {
            (step.Kind, step.Mode, step.Target) = (StepKind.Question, QuestionMode.Cells, cells.Groups[1].Value);
            if (!CellOrRange().IsMatch(step.Target))
                throw new FormatException($"Line {number}: '{step.Target}' is no range.");
            return true;
        }
        if (line[0] == '?' && PlaceLine.Parse(line, number) is { } place)
        {
            (step.Kind, step.Mode, step.Target, step.Text) = (StepKind.Question, QuestionMode.Place, place.Target, place.ToString());
            return true;
        }
        // The sheet's filter (or a table's): shown whole, applied anew, turned off.
        foreach (var (word, kind) in new[] { ("showall", StepKind.ShowAll), ("reapply", StepKind.Reapply), ("unfilter", StepKind.Unfilter) })
        {
            if (line == word || Keyword(line, word) is { } table && TableName().IsMatch(table))
            {
                (step.Kind, step.Target) = (kind, line == word ? "" : line[(word.Length + 1)..].Trim());
                return true;
            }
        }
        var space = line.IndexOf(' ');
        if (space < 0)
            return false;
        var (target, rest) = (line[..space], line[(space + 1)..].TrimStart());
        if (!CellOrRange().IsMatch(target) && !TableName().IsMatch(target))
            return false;
        if (Keyword(rest, "sort") is { } sort)
        {
            (step.Kind, step.Target, step.Text) = (StepKind.Sort, target, sort);
            SortLine.Parse(sort, number);
            return true;
        }
        if (rest == "filter" || Keyword(rest, "filter") is not null)
        {
            (step.Kind, step.Target, step.Text) = (StepKind.Filter, target, rest == "filter" ? "" : rest[7..].Trim());
            FilterLine.Parse(step.Text, number);
            return true;
        }
        if (Keyword(rest, "op") is { } operation)
        {
            (step.Kind, step.Target, step.Text) = (StepKind.Operation, target, operation);
            OperationLine.Parse(operation, number);
            return true;
        }
        if (Keyword(rest, "advanced") is { } advanced)
        {
            if (!CellOrRange().IsMatch(target))
                throw new FormatException($"Line {number}: an advanced filter works on a range.");
            (step.Kind, step.Target, step.Text) = (StepKind.Advanced, target, advanced);
            AdvancedLine.Parse(advanced, number);
            return true;
        }
        return false;
    }

    /// <summary>The words of a line: JSON strings whole, commas and semicolons on their own.</summary>
    internal static List<string> Words(string text, int line)
    {
        var words = new List<string>();
        for (var i = 0; i < text.Length;)
        {
            var c = text[i];
            if (char.IsWhiteSpace(c))
            {
                i++;
                continue;
            }
            if (c is ',' or ';')
            {
                words.Add(c.ToString());
                i++;
                continue;
            }
            if (c == '"')
            {
                var end = i + 1;
                while (end < text.Length && text[end] != '"')
                    end += text[end] == '\\' ? 2 : 1;
                if (end >= text.Length)
                    throw new FormatException($"Line {line}: a text between quotes is not closed.");
                words.Add(text[i..(end + 1)]);
                i = end + 1;
                continue;
            }
            var start = i;
            while (i < text.Length && !char.IsWhiteSpace(text[i]) && text[i] is not (',' or ';' or '"'))
                i++;
            words.Add(text[start..i]);
        }
        return words;
    }

    /// <summary>A JSON string of a line as the text it stands for.</summary>
    internal static string Text(string word, int line)
    {
        try
        {
            return JsonSerializer.Deserialize(word, QuestionsJson.Default.String) ?? "";
        }
        catch (JsonException)
        {
            throw new FormatException($"Line {line}: {word} is no JSON string.");
        }
    }

    /// <summary>A color as six hexadecimal digits, red, green and blue.</summary>
    internal static uint Color(string word, int line) =>
        word.Length == 6 && uint.TryParse(word, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb)
            ? rgb : throw new FormatException($"Line {line}: '{word}' is no color (RRGGBB).");
}

/// <summary>A key of a sort line: a column (or a row, where columns are sorted) and how its cells order the lines.</summary>
public sealed record SortLineKey(int Index, bool Descending, bool Numbers, string? List, int ListNumber, uint? Fill, uint? Font, string? IconSet, int Icon, bool NoIcon = false)
{
    /// <summary>The field of the entities in the cells the lines are ordered by; null for the cells themselves.</summary>
    public string? Field { get; init; }
}

/// <summary>
/// A sort line after its range or table: the keys, comma after comma, each a column's letter (a row's number where
/// the columns are sorted) with what it says, and after a semicolon the options:
/// <c>B desc, A numbers, C list "Lo,Mid,Hi"; header case</c>. A key's words: asc, desc; numbers (texts that read as
/// numbers sorted as numbers); list "a,b,c" (a custom order) or list 3 (Excel's list of that number); fill RRGGBB,
/// font RRGGBB (that cell or font color first, or last with desc); icon 3Arrows 2 (that icon of the set), noicon; field "Name"
/// (what the entities in the cells have in that field). Options:
/// header, noheader, guess (Excel guesses whether the first line is headers), case, columns (left to right), classic
/// (the range's own Sort method, three keys by value at most, instead of the sheet's Sort object). Excel guesses in
/// the range's Sort method alone (its Sort object takes a guess for no headers): a guess is asked of that method.
/// </summary>
public sealed class SortLine
{
    public readonly List<SortLineKey> Keys = [];

    /// <summary>Whether the first line holds headers: 0 no, 1 yes, 2 as Excel guesses.</summary>
    public int Header;

    public bool MatchCase, Columns, Classic;

    public static SortLine Parse(string text, int line)
    {
        var words = Questions.Words(text, line);
        var sort = new SortLine();
        var at = 0;
        var byRow = (bool?)null;
        while (at < words.Count && words[at] != ";")
        {
            var index = words[at++];
            int number;
            bool row;
            if (index.All(char.IsAsciiDigit) && int.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out var r) && r is >= 1 and <= 1048576)
                (number, row) = (r - 1, true);
            else if (index.All(char.IsAsciiLetter) && index.Length <= 3 && FreeSlate.Xlsx.CellRef.TryParse(index + "1", out var cell))
                (number, row) = (cell.Column, false);
            else
                throw new FormatException($"Line {line}: a sort key begins with a column's letter (a row's number to sort columns), not '{index}'.");
            if (byRow != null && byRow != row)
                throw new FormatException($"Line {line}: the keys are all columns or all rows.");
            byRow = row;
            var (descending, numbers, list, listNumber, fill, font, set, icon, noIcon) = (false, false, (string?)null, 0, (uint?)null, (uint?)null, (string?)null, 0, false);
            string? field = null;
            while (at < words.Count && words[at] is not ("," or ";"))
            {
                var word = words[at++];
                switch (word)
                {
                    case "asc":
                        descending = false;
                        break;
                    case "desc":
                        descending = true;
                        break;
                    case "numbers":
                        numbers = true;
                        break;
                    case "list" when at < words.Count:
                        if (words[at].StartsWith('"'))
                            list = Questions.Text(words[at++], line);
                        else if (int.TryParse(words[at++], NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n >= 1)
                            listNumber = n;
                        else
                            throw new FormatException($"Line {line}: a list is \"a,b,c\" or the number of one of Excel's.");
                        break;
                    case "field" when at < words.Count:
                        field = Questions.Text(words[at++], line);
                        break;
                    case "fill" when at < words.Count:
                        fill = Questions.Color(words[at++], line);
                        break;
                    case "font" when at < words.Count:
                        font = Questions.Color(words[at++], line);
                        break;
                    case "icon" when at + 1 < words.Count:
                        set = words[at++];
                        if (!int.TryParse(words[at++], NumberStyles.None, CultureInfo.InvariantCulture, out icon) || icon < 1 || IconSets.Number(set) == 0)
                            throw new FormatException($"Line {line}: an icon is a set's name and the icon's number, 'icon 3Arrows 2'.");
                        break;
                    case "noicon":
                        noIcon = true;
                        break;
                    default:
                        throw new FormatException($"Line {line}: '{word}' says nothing about a sort key.");
                }
            }
            sort.Keys.Add(new SortLineKey(number, descending, numbers, list, listNumber, fill, font, set, icon, noIcon) { Field = field });
            if (at < words.Count && words[at] == ",")
                at++;
        }
        if (sort.Keys.Count == 0)
            throw new FormatException($"Line {line}: a sort needs a key.");
        for (at++; at < words.Count; at++)
        {
            switch (words[at])
            {
                case "header": sort.Header = 1; break;
                case "noheader": sort.Header = 0; break;
                case "guess": sort.Header = 2; break;
                case "case": sort.MatchCase = true; break;
                case "columns": sort.Columns = true; break;
                case "classic": sort.Classic = true; break;
                default: throw new FormatException($"Line {line}: '{words[at]}' is no option of a sort (header, noheader, guess, case, columns, classic).");
            }
        }
        if (sort.Header == 2)
            sort.Classic = true;
        if (sort.Classic && (sort.Keys.Count > 3 || sort.Keys.Any(k => k.Fill != null || k.Font != null || k.IconSet != null || k.NoIcon || k.List != null)))
            throw new FormatException($"Line {line}: the classic sort takes three keys by value at most, and custom lists by number.");
        if (byRow == true != sort.Columns)
            throw new FormatException($"Line {line}: rows are sorted by columns (letters), columns by rows (numbers, with the option columns).");
        return sort;
    }
}

/// <summary>What a filter line asks of its column.</summary>
public enum FilterLineKind
{
    /// <summary>No column: the filter is turned on.</summary>
    On,
    /// <summary>A column without criteria: its filter is taken away.</summary>
    Clear,
    Values,
    Dates,
    Custom,
    Top,
    Dynamic,
    Fill,
    NoFill,
    Font,
    AutomaticFont,
    Icon,
    NoIcon,
}

/// <summary>
/// A filter line after its range or table: nothing (the filter turned on), or the column's number in the range and
/// what it keeps: <c>2</c> (the column's filter taken away); <c>2 values "a", "1.5", blank</c> (the texts the cells
/// show); <c>2 dates year 2023, month 2024-03, day 2024-05-07</c>; <c>2 "&gt;=5" and "&lt;10"</c>, <c>2 "=a*" or "b?"</c>
/// (custom criteria in English notation); <c>2 top 3</c>, <c>2 bottom 10%</c>; <c>2 dynamic thismonth</c> (today,
/// yesterday, tomorrow, this/last/next week, month, quarter, year, yeartodate, q1 to q4, m1 to m12, above, below);
/// <c>2 fill FF0000</c>, <c>2 nofill</c>, <c>2 font 0000FF</c>, <c>2 autofont</c>, <c>2 icon 3Arrows 1</c>, <c>2 noicon</c>.
/// With <c>field "Name"</c> behind the column's number it asks a field of the entities in the cells: <c>2 field "Population" top 3</c>.
/// </summary>
public sealed class FilterLine
{
    public FilterLineKind Kind;

    /// <summary>The column's number in the range, from 1.</summary>
    public int Field;

    /// <summary>The field of the entities in the cells the filter asks; null for the cells themselves.</summary>
    public string? SubField;

    /// <summary>The values kept (null for the blanks), or the criteria.</summary>
    public readonly List<string?> Values = [];

    /// <summary>Two criteria both (and) or either (or).</summary>
    public bool Or;

    /// <summary>Date groups: the level (0 year, 1 month, 2 day, 3 hour, 4 minute, 5 second) and the date.</summary>
    public readonly List<(int Level, DateTime Date)> Dates = [];

    /// <summary>For top and bottom: the number of items or percent.</summary>
    public double Count;
    public bool Bottom, Percent;

    /// <summary>Excel's number of a dynamic filter (XlDynamicFilterCriteria).</summary>
    public int Dynamic;

    public uint Color;
    public string? IconSet;
    public int Icon;

    public static readonly string[] DynamicNames =
    [
        "today", "yesterday", "tomorrow", "thisweek", "lastweek", "nextweek", "thismonth", "lastmonth", "nextmonth",
        "thisquarter", "lastquarter", "nextquarter", "thisyear", "lastyear", "nextyear", "yeartodate",
        "q1", "q2", "q3", "q4", "m1", "m2", "m3", "m4", "m5", "m6", "m7", "m8", "m9", "m10", "m11", "m12", "above", "below",
    ];

    static readonly string[] Levels = ["year", "month", "day", "hour", "minute", "second"];

    public static FilterLine Parse(string text, int line)
    {
        var filter = new FilterLine();
        var words = Questions.Words(text, line);
        if (words.Count == 0)
            return filter;
        if (!int.TryParse(words[0], NumberStyles.None, CultureInfo.InvariantCulture, out filter.Field) || filter.Field is < 1 or > 16384)
            throw new FormatException($"Line {line}: a filter names its column by its number in the range, from 1.");
        filter.Kind = FilterLineKind.Clear;
        if (words.Count > 3 && words[1] == "field")
        {
            filter.SubField = Questions.Text(words[2], line);
            words.RemoveRange(1, 2);
        }
        if (words.Count == 1)
            return filter;
        var at = 2;
        switch (words[1])
        {
            case "values":
                filter.Kind = FilterLineKind.Values;
                for (; at < words.Count; at++)
                {
                    if (words[at] == ",")
                        continue;
                    filter.Values.Add(words[at] == "blank" ? null : words[at].StartsWith('"') ? Questions.Text(words[at], line)
                        : throw new FormatException($"Line {line}: a value is a text between quotes or blank."));
                }
                break;
            case "dates":
                filter.Kind = FilterLineKind.Dates;
                for (; at < words.Count; at++)
                {
                    if (words[at] == ",")
                        continue;
                    var level = Array.IndexOf(Levels, words[at]);
                    if (level < 0 || at + 1 >= words.Count
                        || !DateTime.TryParseExact(words[++at], ["yyyy", "yyyy-MM", "yyyy-MM-dd", "yyyy-MM-ddTHH", "yyyy-MM-ddTHH:mm", "yyyy-MM-ddTHH:mm:ss"],
                            CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
                        throw new FormatException($"Line {line}: a date group is year, month, day, hour, minute or second and a date, 'month 2024-03'.");
                    filter.Dates.Add((level, date));
                }
                break;
            case "top" or "bottom" when words.Count == 3:
                filter.Kind = FilterLineKind.Top;
                filter.Bottom = words[1] == "bottom";
                var count = words[2];
                filter.Percent = count.EndsWith('%');
                if (!double.TryParse(filter.Percent ? count[..^1] : count, NumberStyles.Float, CultureInfo.InvariantCulture, out filter.Count))
                    throw new FormatException($"Line {line}: top and bottom take a number, or a number of percent.");
                break;
            case "dynamic" when words.Count == 3:
                filter.Kind = FilterLineKind.Dynamic;
                filter.Dynamic = Array.IndexOf(DynamicNames, words[2]) + 1;
                if (filter.Dynamic == 0)
                    throw new FormatException($"Line {line}: '{words[2]}' is no dynamic filter.");
                break;
            case "above" or "below" when words.Count == 2:
                filter.Kind = FilterLineKind.Dynamic;
                filter.Dynamic = Array.IndexOf(DynamicNames, words[1]) + 1;
                break;
            case "fill" when words.Count == 3:
                (filter.Kind, filter.Color) = (FilterLineKind.Fill, Questions.Color(words[2], line));
                break;
            case "font" when words.Count == 3:
                (filter.Kind, filter.Color) = (FilterLineKind.Font, Questions.Color(words[2], line));
                break;
            case "nofill" when words.Count == 2:
                filter.Kind = FilterLineKind.NoFill;
                break;
            case "autofont" when words.Count == 2:
                filter.Kind = FilterLineKind.AutomaticFont;
                break;
            case "noicon" when words.Count == 2:
                filter.Kind = FilterLineKind.NoIcon;
                break;
            case "icon" when words.Count == 4:
                filter.Kind = FilterLineKind.Icon;
                filter.IconSet = words[2];
                if (!int.TryParse(words[3], NumberStyles.None, CultureInfo.InvariantCulture, out filter.Icon) || filter.Icon < 1 || IconSets.Number(filter.IconSet) == 0)
                    throw new FormatException($"Line {line}: an icon is a set's name and the icon's number, 'icon 3Arrows 2'.");
                break;
            default:
                if (!words[1].StartsWith('"'))
                    throw new FormatException($"Line {line}: '{words[1]}' is no filter.");
                filter.Kind = FilterLineKind.Custom;
                filter.Values.Add(Questions.Text(words[1], line));
                if (words.Count == 4 && words[2] is "and" or "or" && words[3].StartsWith('"'))
                {
                    filter.Or = words[2] == "or";
                    filter.Values.Add(Questions.Text(words[3], line));
                }
                else if (words.Count != 2)
                    throw new FormatException($"Line {line}: custom criteria are one, or two joined by and or or.");
                break;
        }
        return filter;
    }
}

/// <summary>
/// An advanced filter line after its range: the criteria range (or none), where to copy the rows kept (copy H1, or a
/// range), and whether only unique records are kept: <c>F1:G3 copy H1 unique</c>.
/// </summary>
public sealed class AdvancedLine
{
    public string? Criteria, CopyTo;
    public bool Unique;

    public static AdvancedLine Parse(string text, int line)
    {
        var advanced = new AdvancedLine();
        var words = text.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        for (var at = 0; at < words.Length; at++)
        {
            switch (words[at])
            {
                case "none":
                    break;
                case "unique":
                    advanced.Unique = true;
                    break;
                case "copy" when at + 1 < words.Length:
                    advanced.CopyTo = words[++at];
                    break;
                default:
                    if (at != 0 || !FreeSlate.Xlsx.RangeRef.TryParse(words[at], out _))
                        throw new FormatException($"Line {line}: an advanced filter is the criteria range (or none), 'copy H1' and 'unique' where they apply.");
                    advanced.Criteria = words[at];
                    break;
            }
        }
        if (advanced.CopyTo != null && !FreeSlate.Xlsx.RangeRef.TryParse(advanced.CopyTo, out _))
            throw new FormatException($"Line {line}: '{advanced.CopyTo}' is no place to copy to.");
        return advanced;
    }
}

/// <summary>Excel's sets of icons by the names files give them, in the order of their numbers (XlIconSet).</summary>
public static class IconSets
{
    public static readonly string[] Names =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
        "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating",
        "5Quarters", "3Stars", "3Triangles", "5Boxes",
    ];

    /// <summary>Excel's number of a set (from 1); 0 for a name that is none.</summary>
    public static int Number(string name) => Array.IndexOf(Names, name) + 1;

    /// <summary>The icons of the sets as Excel's object model numbers them (XlIcon), the lowest values' first.</summary>
    static readonly int[][] Icons =
    [
        [3, 2, 1], [6, 5, 4], [9, 8, 7], [12, 11, 10], [16, 15, 14], [18, 17, 10], [21, 20, 19], [24, 23, 22],
        [3, 26, 25, 1], [6, 28, 27, 4], [32, 31, 30, 29], [38, 39, 40, 41], [13, 12, 11, 10], [3, 26, 2, 25, 1], [6, 28, 5, 27, 4], [37, 38, 39, 40, 41],
        [36, 35, 34, 33, 32], [44, 43, 42], [47, 46, 45], [52, 51, 50, 49, 48],
    ];

    /// <summary>The number of an icon written as "3Arrows:2", the second of its set; -1 for "none", no icon.</summary>
    public static int Icon(string text) => text == "none" ? -1 : Icons[Number(text[..text.IndexOf(':')]) - 1][int.Parse(text.AsSpan(text.IndexOf(':') + 1), CultureInfo.InvariantCulture) - 1];
}
