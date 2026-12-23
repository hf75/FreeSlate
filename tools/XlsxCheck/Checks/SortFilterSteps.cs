using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// The engine's side of the lines that sort and filter (see <see cref="SortLine"/>, <see cref="FilterLine"/>,
/// <see cref="AdvancedLine"/>), and of the questions about the cells and the markup they leave, held against Excel's
/// answers.
/// </summary>
public static class SortFilterSteps
{
    /// <summary>The lines the engine refused, by workbook, with its words.</summary>
    static readonly ConditionalWeakTable<Workbook, Dictionary<int, string>> refused = new();

    static Dictionary<int, string> Refused(Workbook book) => refused.GetOrCreateValue(book);

    static readonly ConditionalWeakTable<Workbook, Dictionary<int, string>> refusedOperations = new();

    static Dictionary<int, string> RefusedOperations(Workbook book) => refusedOperations.GetOrCreateValue(book);

    /// <summary>Does a line that sorts or filters; what the engine refuses is noted by the line.</summary>
    public static void Apply(Workbook book, Worksheet sheet, Step step)
    {
        try
        {
            Do(book, sheet, step);
        }
        catch (InvalidOperationException e)
        {
            (step.Kind == StepKind.Operation ? RefusedOperations(book) : Refused(book))[step.Line] = e.Message;
        }
        catch (NotSupportedException e)
        {
            (step.Kind == StepKind.Operation ? RefusedOperations(book) : Refused(book))[step.Line] = "not supported: " + e.Message;
        }
    }

    /// <summary>Excel's own custom lists by their numbers, as a German Excel 16 on Windows has them (measured, sort/07).</summary>
    static readonly string[][] Lists =
    [
        ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
        ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
        ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"],
        ["Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag"],
        ["Jan", "Feb", "Mrz", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"],
        ["Januar", "Februar", "M\u00E4rz", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"],
    ];

    static void Do(Workbook book, Worksheet sheet, Step step)
    {
        // Excel calculates as it goes: the values sorted and filtered are those of the formulas now.
        book.Calculate();
        switch (step.Kind)
        {
            case StepKind.Table:
                {
                    var parts = step.Text.Split(';', StringSplitOptions.TrimEntries);
                    sheet.AddTable(RangeRef.Parse(parts[0]), step.Target, headers: !parts.Contains("noheader"));
                    break;
                }
            case StepKind.Sort:
                {
                    var line = SortLine.Parse(step.Text, step.Line);
                    var keys = line.Keys.Select(k => new SortField(k.Index, k.Descending)
                    {
                        On = k.Fill != null ? SortOn.CellColor : k.Font != null ? SortOn.FontColor : k.IconSet != null ? SortOn.Icon : SortOn.Values,
                        Color = k.Fill ?? k.Font,
                        IconSet = k.IconSet,
                        Icon = k.Icon,
                        Field = k.Field,
                        TextAsNumbers = k.Numbers,
                        CustomOrder = k.List != null ? k.List.Split(',') : k.ListNumber > 0 ? k.ListNumber <= Lists.Length ? Lists[k.ListNumber - 1]
                            : throw new NotSupportedException($"Excel's list {k.ListNumber} is not known here") : null,
                    }).ToArray();
                    var header = line.Header switch { 1 => SortHeader.Yes, 2 => SortHeader.Guess, _ => SortHeader.No };
                    var orientation = line.Columns ? SortOrientation.Columns : SortOrientation.Rows;
                    if (Questions.IsRange(step.Target))
                        sheet.Sort(RangeRef.Parse(step.Target), keys, header, line.MatchCase, orientation);
                    else
                        TableOf(book, step).Sort(keys, line.MatchCase);
                    break;
                }
            case StepKind.Filter:
                {
                    var line = FilterLine.Parse(step.Text, step.Line);
                    if (!Questions.IsRange(step.Target))
                    {
                        if (line.Kind == FilterLineKind.On)
                            TableOf(book, step).AutoFilter();
                        else
                            TableOf(book, step).AutoFilter(line.Field, Criteria(line));
                        break;
                    }
                    var range = RangeRef.Parse(step.Target);
                    if (line.Kind == FilterLineKind.On)
                    {
                        sheet.AutoFilter(range);
                        break;
                    }
                    sheet.AutoFilter(range, line.Field, Criteria(line));
                    break;
                }
            case StepKind.ShowAll when step.Target.Length > 0:
                TableOf(book, step).ShowAllData();
                break;
            case StepKind.ShowAll:
                sheet.ShowAllData();
                break;
            case StepKind.Reapply when step.Target.Length > 0:
                TableOf(book, step).ApplyFilter();
                break;
            case StepKind.Reapply:
                sheet.ApplyFilter();
                break;
            case StepKind.Unfilter when step.Target.Length > 0:
                TableOf(book, step).RemoveAutoFilter();
                break;
            case StepKind.Unfilter:
                sheet.RemoveAutoFilter();
                break;
            case StepKind.Operation:
                OperationSteps.Do(book, sheet, step);
                break;
            case StepKind.Advanced:
                {
                    var line = AdvancedLine.Parse(step.Text, step.Line);
                    sheet.AdvancedFilter(RangeRef.Parse(step.Target), line.Criteria != null ? RangeRef.Parse(line.Criteria) : null,
                        line.CopyTo != null ? RangeRef.Parse(line.CopyTo) : null, line.Unique);
                    break;
                }
            default:
                throw new NotSupportedException($"{step.Kind} is not known here");
        }
    }

    static Table TableOf(Workbook book, Step step) => book.Tables[step.Target] ?? throw new InvalidOperationException($"There is no table {step.Target}.");

    /// <summary>What a filter line keeps, as the engine takes it.</summary>
    static ColumnFilter? Criteria(FilterLine line) => line.SubField is { } field ? Kept(line)?.OfField(field) : Kept(line);

    static ColumnFilter? Kept(FilterLine line) => line.Kind switch
    {
        FilterLineKind.Clear => null,
        FilterLineKind.Values => ColumnFilter.Equal(line.Values.ToArray()),
        FilterLineKind.Dates => ColumnFilter.Equal([], false, line.Dates.Select(d => new DateGroup((DateGrouping)d.Level, d.Date))),
        FilterLineKind.Custom => ColumnFilter.Matching(line.Values[0]!, line.Values.Count > 1 ? line.Values[1] : null, line.Or),
        FilterLineKind.Top => line.Bottom ? ColumnFilter.Least(line.Count, line.Percent) : ColumnFilter.Top(line.Count, line.Percent),
        FilterLineKind.Dynamic => ColumnFilter.Of((DynamicFilter)(line.Dynamic - 1)),
        FilterLineKind.Fill => ColumnFilter.Filled(line.Color),
        FilterLineKind.NoFill => ColumnFilter.Filled(null),
        FilterLineKind.Font => ColumnFilter.Font(line.Color),
        FilterLineKind.AutomaticFont => ColumnFilter.Font(null),
        FilterLineKind.Icon => ColumnFilter.WithIcon(line.IconSet!, line.Icon),
        FilterLineKind.NoIcon => throw new NotSupportedException("filters by no icon are still to come"),
        _ => throw new NotSupportedException($"{line.Kind} is not known here"),
    };

    /// <summary>A question about the cells or the markup: true where the engine says what Excel said, null where it cannot say.</summary>
    public static (bool? Same, string Detail) Ask(Workbook book, Worksheet sheet, Step step, JsonElement answer)
    {
        if (step.Mode == QuestionMode.Place)
        {
            book.Calculate();
            var (theirs, mine) = (answer.TryGetProperty("is", out var place) ? place.GetString() : null, PlaceLine.Read(step.Text).Ask(sheet));
            return theirs == null ? (null, "Excel gave no answer: " + answer) : (theirs == mine, theirs == mine ? "" : $"Excel {theirs}, the engine {mine}");
        }
        if (!answer.TryGetProperty(step.Mode is QuestionMode.Markup or QuestionMode.Tables ? "markup" : "cells", out _))
            return (null, "Excel gave no answer: " + (answer.TryGetProperty("problem", out var problem) ? problem.ToString() : answer.ToString()));
        if (step.Mode is QuestionMode.Markup or QuestionMode.Tables)
        {
            using var saved = new MemoryStream();
            book.Save(saved);
            var mine = step.Mode == QuestionMode.Tables ? SortFilterMarkup.Tables(saved.ToArray(), sheet.Name) : SortFilterMarkup.Read(saved.ToArray(), sheet.Name);
            var theirs = answer.GetProperty("markup").EnumerateArray().Select(e => e.GetString() ?? "").ToList();
            var refusedMine = Refused(book).Keys.Where(k => k < step.Line).OrderBy(k => k).ToList();
            var refusedTheirs = answer.TryGetProperty("refusedSteps", out var list) ? list.EnumerateObject().Select(p => int.Parse(p.Name, CultureInfo.InvariantCulture)).OrderBy(k => k).ToList() : [];
            var differences = new List<string>();
            foreach (var line in theirs.Except(mine))
                differences.Add("Excel: " + line);
            foreach (var line in mine.Except(theirs))
                differences.Add("engine: " + line);
            if (!refusedMine.SequenceEqual(refusedTheirs))
                differences.Add($"refused by Excel: lines {string.Join(",", refusedTheirs)}; by the engine: {string.Join(",", refusedMine.Select(k => $"{k} ({Refused(book)[k]})"))}");
            return differences.Count == 0 ? (true, "") : (false, string.Join("\n        ", differences));
        }
        book.Calculate();
        var range = RangeRef.Parse(step.Target);
        var expected = answer.GetProperty("cells").EnumerateArray().ToList();
        var different = new List<string>();
        var i = 0;
        // Notes and hyperlinks as the engine saves them.
        var (notes, links) = (new Dictionary<string, string>(), new Dictionary<string, string>());
        if (expected.Any(e => e.TryGetProperty("note", out _) || e.TryGetProperty("link", out _)) || book.Sheets.Count > 0)
        {
            using var saved = new MemoryStream();
            book.Save(saved);
            (notes, links) = SortFilterMarkup.Cells(saved.ToArray(), sheet.Name);
        }
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++, i++)
            {
                if (i >= expected.Count)
                    break;
                var theirs = Describe(expected[i]);
                var mine = Describe(sheet, r, c, expected[i].TryGetProperty("rich", out _));
                var name = new CellRef(r, c).ToString();
                if (notes.TryGetValue(name, out var note))
                    mine += " note:" + note;
                if (links.TryGetValue(name, out var link))
                    mine += " link:" + link;
                if (theirs != mine && !Alike(theirs, mine))
                    different.Add($"{new CellRef(r, c)}: Excel {theirs}, engine {mine}");
            }
        }
        // The operations refused by one side only.
        var operations = answer.TryGetProperty("refused", out var said) ? said.EnumerateObject().Select(p => int.Parse(p.Name, CultureInfo.InvariantCulture)).Order().ToList() : [];
        var own = RefusedOperations(book).Keys.Where(k => k < step.Line).Order().ToList();
        if (!operations.SequenceEqual(own))
            different.Insert(0, $"refused by Excel: lines {string.Join(",", operations)}; by the engine: {string.Join(",", own.Select(k => $"{k} ({RefusedOperations(book)[k]})"))}");
        return different.Count == 0 ? (true, "") : (false, $"{different.Count} cells: " + string.Join("; ", different.Take(40)));
    }

    /// <summary>Whether two cells differ in the last digit of a number a formula gives, or of one that goes with the clock by its seconds.</summary>
    static bool Alike(string theirs, string mine)
    {
        var (first, second) = (theirs.IndexOf(" f:", StringComparison.Ordinal), mine.IndexOf(" f:", StringComparison.Ordinal));
        return first > 0 && second > 0 && theirs[first..] == mine[second..]
               && double.TryParse(theirs[..first], NumberStyles.Float, CultureInfo.InvariantCulture, out var a) && double.TryParse(mine[..second], NumberStyles.Float, CultureInfo.InvariantCulture, out var b)
               && Math.Abs(a - b) <= (theirs.Contains("NOW()", StringComparison.Ordinal) ? 0.001 : theirs.Contains("RAND()", StringComparison.Ordinal) ? 1 : 1e-14 * Math.Abs(a));
    }

    /// <summary>A cell of Excel's answer as one line: its value, formula, number format, colors, note and link.</summary>
    static string Describe(JsonElement cell)
    {
        var parts = new List<string> { Value(cell.GetProperty("v")) };
        foreach (var name in new[] { "f", "rich", "fmt", "fill", "font", "note", "link" })
        {
            if (cell.TryGetProperty(name, out var part))
                parts.Add(name + ":" + (name == "fmt" ? English(part.GetString()!) : part.GetString()));
        }
        return string.Join(" ", parts);

        static string Value(JsonElement value) => value.ValueKind switch
        {
            JsonValueKind.Number => value.GetDouble().ToString("R", CultureInfo.InvariantCulture),
            JsonValueKind.String => JsonSerializer.Serialize(value.GetString(), QuestionsJson.Default.String),
            JsonValueKind.True => "TRUE",
            JsonValueKind.False => "FALSE",
            JsonValueKind.Object => value.GetProperty("e").GetString() ?? "#?",
            _ => "-",
        };
    }

    /// <summary>A number format by one name: a German Excel names some built-in formats by the codes of its country, and its currency by the dollar.</summary>
    static string English(string code) => code switch
    {
        "hh:mm" => "h:mm", "hh:mm:ss" => "h:mm:ss", "mmm yy" => "mmm-yy", "d.m.yy h:mm" => "d/m/yy h:mm", "d.m.yy" => "d/m/yy",
        "$#,##0_);[Red]($#,##0)" => "#,##0 \"€\";[Red]-#,##0 \"€\"", "$#,##0.00_);[Red]($#,##0.00)" => "#,##0.00 \"€\";[Red]-#,##0.00 \"€\"",
        _ => code.Replace("$#", "\"€\"#", StringComparison.Ordinal),
    };

    /// <summary>
    /// What a cell shows that holds a rich value, a picture its alternative text; null for a plain value (see Oracle.RichText).
    /// The newer errors are rich values to Excel always, the older ones where they say more than their name.
    /// </summary>
    internal static string? RichText(Worksheet sheet, int row, int column)
    {
        var (value, rich) = (sheet[row, column], sheet.RichValue(row, column));
        if (value.IsError && (value.Error >= CellError.Spill || rich?.Kind == RichKind.Error))
            return sheet.Workbook.Culture.ErrorText(value.Error);
        return rich == null ? null : sheet.Text(row, column) is { Length: > 0 } text ? text : sheet.HasFormula(row, column) ? "" : sheet.EntryText(row, column);
    }

    /// <summary>
    /// A cell of the engine as <see cref="Describe(JsonElement)"/> writes one of Excel's; one of the newer errors tells its text
    /// only where the answer does (the older answers do not).
    /// </summary>
    static string Describe(Worksheet sheet, int row, int column, bool told)
    {
        var value = sheet[row, column];
        var parts = new List<string>
        {
            value.Kind switch
            {
                ValueKind.Number => value.Number.ToString("R", CultureInfo.InvariantCulture),
                ValueKind.Text => JsonSerializer.Serialize(value.Text, QuestionsJson.Default.String),
                ValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
                ValueKind.Error => value.Error.Text(),
                _ => "-",
            },
        };
        if (sheet.HasFormula(row, column) && sheet.Shown(row, column, Culture.EnUS, braces: false) is { } formula)
            parts.Add("f:" + formula);
        if ((told || !(value.IsError && value.Error >= CellError.Spill)) && RichText(sheet, row, column) is { } rich)
            parts.Add("rich:" + rich);
        var style = sheet.Style(row, column);
        if (style.NumberFormatCode != "General")
            parts.Add("fmt:" + NumberFormat.ToLocal(style.NumberFormatCode, Culture.EnUS));
        var styles = sheet.Workbook.Styles;
        if (style.Fill.Pattern != FillPattern.None)
            parts.Add("fill:" + Hex(style.Fill.Foreground is { } fill ? styles.Resolve(fill) : null, 0xFFFFFF));
        // The color of links is that of the theme, which is another one in Excel's new workbooks.
        if (style.Font.Color is { } color && styles.Resolve(color) is { } rgb && rgb != 0)
            parts.Add("font:" + (color == StyleColor.FromTheme(10) ? "467886" : Hex(rgb, 0)));
        return string.Join(" ", parts);

        static string Hex(uint? rgb, uint otherwise) => (rgb ?? otherwise).ToString("X6", CultureInfo.InvariantCulture);
    }
}
