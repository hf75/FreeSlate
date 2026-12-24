using System.Diagnostics;
using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds Flash Fill (Worksheet.FlashFill) against Excel's: the files of tests/corpus/xlsx/questions/flashfill have small tables,
/// a column of each with its first cells typed, and what Excel fills into the others. `flashfill ask` puts them to Excel. See the
/// README of the questions for the notation.
/// </summary>
public sealed class FlashFillCheck : ICheckCommand
{
    public string Name => "flashfill";

    public string Help => "flashfill [file…]          what Flash Fill makes of columns against Excel's answers; flashfill ask [file…] asks them (--redo: all); --known notes the differences there are as known ones";

    /// <summary>A question: the cells it is put to, and Excel's answer.</summary>
    internal sealed class Question
    {
        /// <summary>The cells Flash Fill is asked for, or what is typed first ("B1=John | B2=Ann"): then it is their whole column.</summary>
        public string Cells = "";
        public string? Answer;

        /// <summary>What is typed before the question.</summary>
        public IEnumerable<(CellRef Cell, string Text)> Typed => Cells.Contains('=')
            ? Cells.Split(" | ").Select(t => t.Split('=', 2)).Select(t => (CellRef.Parse(t[0].Trim()), t[1].Trim()))
            : [];

        /// <summary>The cells it is asked for.</summary>
        public RangeRef Range(Case of) => Typed.Select(t => (CellRef?)t.Cell).FirstOrDefault() is { } first
            ? new RangeRef(0, first.Column, of.Rows.Count - 1, first.Column) : RangeRef.Parse(Cells.Length > 0 ? Cells : of.LastColumn);

        /// <summary>What the engine answers otherwise, where that is known to stay so.</summary>
        public string? Known;
    }

    internal sealed class Case
    {
        public string Name = "";
        public readonly List<string[]> Rows = [];

        /// <summary>What is done to the sheet after its cells were filled: a range, a word and what follows it.</summary>
        public readonly List<(string Cells, string What, string Value)> Steps = [];
        public readonly List<Question> Questions = [];

        /// <summary>The last column of the table, from its first row to its last: what a question without cells is about.</summary>
        public string LastColumn => $"{CellRef.ColumnName(Rows.Max(r => r.Length) - 1)}1:{CellRef.ColumnName(Rows.Max(r => r.Length) - 1)}{Rows.Count}";
    }

    static string Folder => Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions", "flashfill");

    internal static List<Case> Read(string path)
    {
        var cases = new List<Case>();
        foreach (var raw in File.ReadLines(path))
        {
            var line = raw.Trim();
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("== ", StringComparison.Ordinal))
                cases.Add(new Case { Name = line[3..] });
            else if (cases.Count == 0)
                throw new FormatException($"{path}: a table begins with '== name'");
            else if (line[0] == '|')
                cases[^1].Rows.Add([.. line[1..].TrimEnd('|').Split('|').Select(c => c.Trim())]);
            else if (line[0] == '?')
                cases[^1].Questions.Add(new Question { Cells = line[1..].Trim() });
            else if (line[0] == '>')
                cases[^1].Questions[^1].Answer = line[1..].Trim();
            else if (line[0] == '!')
                cases[^1].Questions[^1].Known = line[1..].Trim();
            else
            {
                var words = line.Split(' ', 3);
                cases[^1].Steps.Add((words[0], words[1], words.Length > 2 ? words[2] : ""));
            }
        }
        return cases;
    }

    /// <summary>Writes the answers into the file, behind each question.</summary>
    internal static void Write(string path, IReadOnlyList<Case> cases)
    {
        var text = new StringBuilder();
        var (at, question) = (-1, 0);
        foreach (var line in File.ReadAllLines(path))
        {
            if (line.StartsWith("== ", StringComparison.Ordinal))
                (at, question) = (at + 1, 0);
            if (line.StartsWith('>') || line.StartsWith('!'))
                continue;
            text.Append(line).Append('\n');
            if (line.StartsWith('?') && cases[at].Questions[question++] is { Answer: { } answer } asked)
            {
                text.Append(answer.Length > 0 ? "> " + answer : ">").Append('\n');
                if (asked.Known is { } known)
                    text.Append("! ").Append(known).Append('\n');
            }
        }
        File.WriteAllText(path, text.ToString());
    }

    /// <summary>
    /// A cell of the notation: nothing, a number, a logical value, an error, a formula, a date (d:2024-03-15), a text (behind an apostrophe where it
    /// would read as something else), what a user types in German (~2.1.2003); \s is a blank, \n a line break, \b a bar.
    /// </summary>
    internal static object? Value(string cell)
    {
        if (cell.Length == 0)
            return null;
        if (cell.StartsWith("d:", StringComparison.Ordinal))
            return DateTime.ParseExact(cell[2..], "yyyy-MM-dd", CultureInfo.InvariantCulture).ToOADate();
        if (cell is "TRUE" or "FALSE")
            return cell == "TRUE";
        if (cell[0] != '\'' && double.TryParse(cell, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return number;
        return (cell[0] == '\'' ? cell[1..] : cell).Replace("\\s", " ").Replace("\\n", "\n").Replace("\\b", "|");
    }

    /// <summary>The notation of what a cell holds, with the number format it got.</summary>
    internal static string Text(object? value, string? format)
    {
        var text = value switch
        {
            null => "",
            bool said => said ? "TRUE" : "FALSE",
            double number => number.ToString("R", CultureInfo.InvariantCulture),
            string s when s.Length == 0 || Value(s) is not string || s[0] is '\'' or '#' or '=' => "'" + Escaped(s),
            string s => Escaped(s),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
        };
        return format == null ? text : $"{text} {{{format}}}";

        static string Escaped(string s)
        {
            s = s.Replace("\n", "\\n").Replace("|", "\\b");
            if (s.StartsWith(' '))
                s = "\\s" + s[1..];
            return s.EndsWith(' ') ? s[..^1] + "\\s" : s;
        }
    }

    public int Run(List<string> words, List<string> options)
    {
        var asking = words.FirstOrDefault() == "ask";
        var files = words.Skip(asking ? 1 : 0).Select(w => File.Exists(w) ? w : Path.Combine(Folder, w + ".txt")).ToList();
        if (files.Count == 0)
            files = [.. Directory.GetFiles(Folder, "*.txt").Order(StringComparer.Ordinal)];
        if (asking)
            return OperatingSystem.IsWindows() ? FlashFillTruth.Run(files, options.Contains("--redo")) : 1;
        var lines = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var (alike, known, slowest) = (0, 0, TimeSpan.Zero);
        foreach (var file in files)
        {
            var name = Path.GetFileNameWithoutExtension(file);
            var cases = Read(file);
            foreach (var of in cases)
            {
                foreach (var question in of.Questions.Where(q => q.Answer != null))
                {
                    var (given, took) = Ask(of, question);
                    if (options.Contains("--known"))
                        question.Known = given == question.Answer ? null : given;
                    slowest = took > slowest ? took : slowest;
                    var same = given == question.Answer;
                    // A difference that is known has to be the one that was noted.
                    var noted = !same && question.Known == given;
                    alike += same ? 1 : 0;
                    known += noted ? 1 : 0;
                    var label = $"{name}: {of.Name}: {(question.Cells.Length > 0 ? question.Cells : of.LastColumn)}";
                    lines[label] = same ? "ok" : noted ? "ok, known to differ" : "otherwise " + given;
                    if (!same && !noted && options.Contains("--verbose"))
                        Console.WriteLine($"{label}\n    Excel  {question.Answer}\n    engine {given}");
                }
            }
            if (options.Contains("--known"))
                Write(file, cases);
        }
        Console.WriteLine($"flashfill: {lines.Count} questions, {alike} as Excel, {known} known to differ, {lines.Count - alike - known} otherwise; the longest took {slowest.TotalMilliseconds:F0} ms");
        Baseline.Update("flashfill", lines);
        return 0;
    }

    /// <summary>What the engine makes of a question, written as Excel's answers are.</summary>
    internal static (string Answer, TimeSpan Took) Ask(Case asked, Question question)
    {
        using var book = Workbook.Create("Sheet1");
        book.Culture = Culture.DeDE;
        // The day Excel was asked: what "2.1." says depends on it.
        book.Clock = () => new DateTime(2026, 12, 24, 12, 0, 0);
        var sheet = book.Sheets[0];
        for (var r = 0; r < asked.Rows.Count; r++)
        {
            for (var c = 0; c < asked.Rows[r].Length; c++)
                Fill(sheet, r, c, asked.Rows[r][c]);
        }
        foreach (var (cells, what, value) in asked.Steps)
        {
            switch (what)
            {
                case "format":
                    sheet.Format(cells, new FormatChange { NumberFormat = value });
                    break;
                case "table":
                    sheet.AddTable(cells);
                    break;
                case "hide" when char.IsAsciiDigit(cells[0]):
                    sheet.HideRows(RangeRef.Parse(cells).Row, RangeRef.Parse(cells).LastRow);
                    break;
                case "hide":
                    sheet.HideColumns(RangeRef.Parse(cells).Column, RangeRef.Parse(cells).LastColumn);
                    break;
                case "clear":
                    sheet.ClearCells(cells, CellClear.Contents);
                    break;
                case "flash":
                    sheet.FlashFill(cells);
                    break;
                case "set":
                    Fill(sheet, CellRef.Parse(cells).Row, CellRef.Parse(cells).Column, value);
                    break;
                case "merge":
                    sheet.Merge(cells);
                    break;
                default:
                    throw new InvalidOperationException("flashfill: no word " + what);
            }
        }
        foreach (var (cell, text) in question.Typed)
            Fill(sheet, cell.Row, cell.Column, text);
        book.Recalculate();
        var range = question.Range(asked);
        var (rows, columns) = (Math.Min(Math.Max(asked.Rows.Count, range.LastRow + 1) + 3, 400), Math.Max(asked.Rows.Max(r => r.Length), range.LastColumn + 1) + 2);
        var before = State(sheet, rows, columns);
        var clock = Stopwatch.StartNew();
        try
        {
            if (!sheet.FlashFill(range))
                return ("refused", clock.Elapsed);
        }
        catch (InvalidOperationException)
        {
            return ("refused", clock.Elapsed);
        }
        var took = clock.Elapsed;
        var after = State(sheet, rows, columns);
        var changed = new List<string>();
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (before[r, c] != after[r, c])
                    changed.Add($"{new CellRef(r, c)}={after[r, c]}");
            }
        }
        return (string.Join(" | ", changed), took);
    }

    static void Fill(Worksheet sheet, int row, int column, string text)
    {
        if (Value(text) is not { } value)
            return;
        if (text[0] == '~')
            sheet.Enter(row, column, text[1..]);
        else if (value is string s && text[0] == '=')
            sheet.SetFormula(row, column, s[1..]);
        else
        {
            sheet[row, column] = value switch { bool said => said, double number => number, _ => (string)value };
            if (text.StartsWith("d:", StringComparison.Ordinal))
                sheet.Format(new CellRef(row, column).ToString(), new FormatChange { NumberFormat = "m/d/yyyy" });
        }
    }

    static string[,] State(Worksheet sheet, int rows, int columns)
    {
        var state = new string[rows, columns];
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                var value = sheet[r, c];
                if (value.Kind == ValueKind.Empty)
                {
                    state[r, c] = "";
                    continue;
                }
                // The formats of amounts that go with the user's country: Excel was asked for the English ones.
                var format = sheet.Workbook.Styles.CellFormat(sheet.FormatIndex(r, c)).NumberFormatId switch
                {
                    5 => "$#,##0_);($#,##0)",
                    6 => "$#,##0_);[Red]($#,##0)",
                    7 => "$#,##0.00_);($#,##0.00)",
                    8 => "$#,##0.00_);[Red]($#,##0.00)",
                    _ => sheet.Style(r, c).NumberFormat(Culture.EnUS).Code,
                };
                object? held = value.Kind switch { ValueKind.Number => value.Number, ValueKind.Logical => value.Logical, ValueKind.Text => value.Text, _ => "#" + value };
                state[r, c] = Text(held, format is "General" or "" ? null : format);
            }
        }
        return state;
    }
}
