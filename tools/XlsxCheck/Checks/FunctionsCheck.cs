using System.Globalization;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Puts the questions of question files to the engine and holds its results against Excel's answers next to them: the
/// same workbook is built in memory, and every question is calculated the way Excel was asked it (as today's formula,
/// as one of the older kind, or as an array formula for a range).
/// </summary>
public static class FunctionsCheck
{
    enum Outcome
    {
        /// <summary>The same value, numbers to the last bit.</summary>
        Same,
        /// <summary>Numbers that differ in their last digits only.</summary>
        Close,
        Different,
        /// <summary>The engine cannot calculate the formula: a function it does not have yet.</summary>
        NotCalculated,
        /// <summary>The engine cannot read the formula.</summary>
        Unread,
        /// <summary>Excel did not take the question.</summary>
        Refused,
        /// <summary>The engine failed.</summary>
        Fault,
    }

    /// <summary>How many formulas the engine shows as Excel does, and the ones it shows otherwise.</summary>
    static int shownSame;
    static readonly List<string> shownOtherwise = [];

    /// <summary>How many formulas, typed as Excel shows them, the engine takes and shows again as Excel does, and the ones it takes otherwise.</summary>
    static int takenSame;
    static readonly List<string> takenOtherwise = [];

    /// <summary>How many formulas Excel refused the engine refuses too, and the ones it takes; the ones Excel took that the engine refuses.</summary>
    static int refusedToo;
    static readonly List<string> refusedTaken = [];
    static readonly SortedSet<string> takenRefused = new(StringComparer.Ordinal);

    static bool IsFormats(string file) => Path.GetFileName(Path.GetDirectoryName(file)) == "formats";

    public static int Run(List<string> filters, bool verbose, bool list, bool display = false)
    {
        var folder = Path.Combine(Repo.Root, "tests", "corpus", "xlsx", "questions");
        var files = new List<string>();
        foreach (var argument in filters.Count > 0 ? filters : [folder])
        {
            // The questions about formats have a check of their own (XlsxCheck formats), unless they are named.
            if (Directory.Exists(argument))
                files.AddRange(Directory.GetFiles(argument, "*.txt", SearchOption.AllDirectories).Where(f => filters.Count > 0 || !IsFormats(f)));
            else if (File.Exists(argument))
                files.Add(argument);
            else
                files.AddRange(Directory.Exists(folder)
                    ? Directory.GetFiles(folder, "*.txt", SearchOption.AllDirectories).Where(f => f.Contains(argument, StringComparison.OrdinalIgnoreCase))
                    : []);
        }
        files.Sort(StringComparer.Ordinal);
        var totals = new int[Enum.GetValues<Outcome>().Length];
        var missing = new Dictionary<string, int>(StringComparer.Ordinal);
        var lines = new Dictionary<string, string>(StringComparer.Ordinal);
        var shown = 0;
        foreach (var file in files)
        {
            var answers = Questions.AnswersOf(file)!;
            if (!File.Exists(answers))
                continue;
            Questions questions;
            try
            {
                questions = Questions.Parse(File.ReadLines(file));
            }
            catch (FormatException e)
            {
                Console.Error.WriteLine($"{file}: {e.Message}");
                continue;
            }
            if (Questions.HashOf(answers) != questions.Hash)
            {
                Console.Error.WriteLine($"{file}: the answers belong to other questions; ask again with `oracle`.");
                continue;
            }
            var counts = new int[totals.Length];
            var name = Path.GetRelativePath(Repo.Root, file).Replace('\\', '/');
            foreach (var (step, outcome, detail) in Replay(questions, answers, missing))
            {
                counts[(int)outcome]++;
                lines[$"{name}:{step.Line}"] = outcome == Outcome.Same ? "ok" : $"{Word(outcome)} {detail}";
                if (outcome is Outcome.Same or Outcome.Refused || !list && !verbose)
                    continue;
                if (outcome == Outcome.NotCalculated && !verbose)
                    continue;
                if (shown++ < (verbose ? int.MaxValue : 400))
                    Console.WriteLine($"  {Path.GetFileName(file)}:{step.Line}  {step.Source}\n      {Word(outcome)}: {detail}");
            }
            for (var i = 0; i < totals.Length; i++)
                totals[i] += counts[i];
            Console.WriteLine($"{name}: {counts.Sum() - counts[(int)Outcome.Refused]} questions, {counts[(int)Outcome.Same]} the same, {counts[(int)Outcome.Close]} close, "
                              + $"{counts[(int)Outcome.Different]} different, {counts[(int)Outcome.NotCalculated] + counts[(int)Outcome.Unread]} not calculated"
                              + (counts[(int)Outcome.Fault] > 0 ? $", {counts[(int)Outcome.Fault]} FAILED" : ""));
        }
        var asked = totals.Sum() - totals[(int)Outcome.Refused];
        Console.WriteLine($"functions: {files.Count} files, {asked} questions: {totals[(int)Outcome.Same]} the same, {totals[(int)Outcome.Close]} close, "
                          + $"{totals[(int)Outcome.Different]} different, {totals[(int)Outcome.NotCalculated]} not calculated, {totals[(int)Outcome.Unread]} not read, "
                          + $"{totals[(int)Outcome.Fault]} failed; Excel refused {totals[(int)Outcome.Refused]}, the engine {refusedToo} of them");
        if (takenRefused.Count > 0)
            Console.WriteLine($"taken by Excel, refused by the engine: {takenRefused.Count}");
        if (list || display)
        {
            foreach (var line in refusedTaken)
                Console.WriteLine("  refused by Excel, taken by the engine: " + line);
            foreach (var line in takenRefused)
                Console.WriteLine("  taken by Excel, refused by the engine: " + line);
        }
        if (missing.Count > 0)
            Console.WriteLine("not calculated for want of: " + string.Join(", ", missing.OrderByDescending(m => m.Value).ThenBy(m => m.Key, StringComparer.Ordinal).Take(60).Select(m => $"{m.Key} {m.Value}")));
        Console.WriteLine($"formulas shown: {shownSame} as Excel shows them, {shownOtherwise.Count} otherwise");
        if (display)
        {
            foreach (var line in shownOtherwise)
                Console.WriteLine("  " + line);
        }
        Console.WriteLine($"formulas typed: {takenSame} taken as Excel takes them, {takenOtherwise.Count} otherwise");
        if (display)
        {
            foreach (var line in takenOtherwise)
                Console.WriteLine("  " + line);
        }
        if (filters.Count == 0)
            Baseline.Update("functions", lines);
        return totals[(int)Outcome.Different] + totals[(int)Outcome.Fault] > 0 ? 1 : 0;
    }

    static string Word(Outcome outcome) => outcome switch
    {
        Outcome.Same => "ok",
        Outcome.Close => "close",
        Outcome.Different => "different",
        Outcome.NotCalculated => "not calculated",
        Outcome.Unread => "not read",
        Outcome.Refused => "refused",
        _ => "FAILED",
    };

    static IEnumerable<(Step Step, Outcome Outcome, string Detail)> Replay(Questions questions, string answersFile, Dictionary<string, int> missing)
    {
        var answers = new List<JsonDocument>();
        Culture culture;
        // A date written without a year is of the year Excel was asked in, and NOW is near the time it was.
        DateTime asked;
        using (var reader = new StreamReader(answersFile))
        {
            using var head = JsonDocument.Parse(reader.ReadLine()!);
            culture = head.RootElement.TryGetProperty("decimal", out var mark) && mark.GetString() == "," ? Culture.DeDE : Culture.EnUS;
            asked = head.RootElement.TryGetProperty("asked", out var when)
                    && DateTime.TryParse(when.GetString(), CultureInfo.InvariantCulture, DateTimeStyles.None, out var at)
                ? at
                : File.GetLastWriteTime(answersFile);
            while (reader.ReadLine() is { } line)
            {
                if (line.Length > 0)
                    answers.Add(JsonDocument.Parse(line));
            }
        }
        // Answers of old have no formulas in Excel's language; of newer ones, a formula without one reads the same in both.
        var localKnown = answers.Any(a => a.RootElement.TryGetProperty("fl", out _));
        // The sheets in the order the file first names them; a workbook the questions name has its own (and "Sheet1"
        // before any is named is its first).
        var names = questions.Steps.Select(s => s.Sheet).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        var given = questions.Steps is [{ Kind: StepKind.Book } named, ..] ? Path.Combine(Path.GetDirectoryName(answersFile)!, named.Text) : null;
        using var book = given != null ? Workbook.Open(given) : Workbook.Create(names.Length > 0 ? names : ["Sheet1"]);
        // Excel shows the sheet it added last, as a window shows a sheet that is added.
        if (given == null)
            book.ActiveSheet = book.Sheets[^1];
        book.Culture = culture;
        book.Clock = () => asked;
        // Pictures from the web are on their way as long as nothing fetches them.
        book.PictureSource = _ => null;
        if (questions.Steps.Any(s => s.Text.Contains(Questions.Files, StringComparison.Ordinal)))
            book.Connections.Sources.Add(new FilesBeside(Path.GetDirectoryName(answersFile)!));
        var next = 0;
        // With iterative calculation the formulas that lead back to themselves are calculated again whenever Excel
        // calculates: after every cell it is given, every question and every question emptied, a sheet named (two
        // for one added and named). The engine calculates as often, which only such formulas notice.
        var introduced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Where the file asks for it, what changed is calculated after every line, as Excel does on its own.
        var each = false;
        // Excel gets its texts with an apostrophe in front, which only replacing them notices.
        var quoted = questions.Steps.Any(s => s.Kind == StepKind.Operation && s.Text.StartsWith("replace", StringComparison.Ordinal));
        foreach (var step in questions.Steps)
        {
            if (step.Kind == StepKind.Book)
                continue;
            if (step.Kind == StepKind.Calculation)
            {
                each = step.Text == "each";
                continue;
            }
            var sheet = book.Sheet(step.Sheet) ?? book.Sheets[0];
            if (introduced.Add(step.Sheet) && given == null && book.Iterate)
            {
                for (var times = introduced.Count == 1 ? 1 : 2; times > 0; times--)
                    book.Calculate();
            }
            if (step.Kind != StepKind.Question)
            {
                string? problem = null;
                try
                {
                    Put(book, sheet, step, quoted);
                    if (book.Iterate && step.Kind is StepKind.Value or StepKind.Block or StepKind.Formula or StepKind.LegacyFormula or StepKind.ArrayFormula)
                        book.Calculate();
                    else if (each)
                        book.Recalculate();
                }
                catch (Exception e) when (e is FormatException or ArgumentException)
                {
                    problem = e.Message;
                }
                if (problem != null)
                    Console.Error.WriteLine($"{Path.GetFileName(answersFile)}: line {step.Line} ({step.Source}): {problem}");
                continue;
            }
            if (next >= answers.Count)
                yield break;
            var answer = answers[next++].RootElement;
            if (step.Mode is QuestionMode.Cells or QuestionMode.Markup or QuestionMode.Tables or QuestionMode.Place or QuestionMode.Looks)
            {
                var (same, said) = step.Mode == QuestionMode.Looks ? LookSteps.Ask(book, sheet, step, answer) : SortFilterSteps.Ask(book, sheet, step, answer);
                yield return (step, same switch { true => Outcome.Same, false => Outcome.Different, _ => Outcome.NotCalculated }, said);
                continue;
            }
            if (answer.TryGetProperty("refused", out _))
            {
                // What Excel does not take as typed, the engine is not to take either.
                try
                {
                    sheet.ForFile(step.Text, 0, 0);
                    refusedTaken.Add($"{Path.GetFileName(answersFile)}:{step.Line}  {step.Source}");
                }
                catch (FormatException)
                {
                    refusedToo++;
                }
                yield return (step, Outcome.Refused, "");
                continue;
            }
            Outcome outcome;
            string detail;
            try
            {
                (outcome, detail) = Ask(book, sheet, step, answer, missing, localKnown);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                (outcome, detail) = (Outcome.Fault, $"{e.GetType().Name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
            }
            yield return (step, outcome, detail);
        }
    }

    internal static void Put(Workbook book, Worksheet sheet, Step step, bool quoted = false)
    {
        void Set(int row, int column, CellValue value)
        {
            if (quoted && value.IsText)
                sheet.Quote(row, column, value.Text);
            else
                sheet[row, column] = value;
        }

        switch (step.Kind)
        {
            case StepKind.Iterate:
                {
                    var parts = step.Text.Split(' ');
                    book.Iterate = parts[0] != "off";
                    if (book.Iterate)
                        (book.MaxIterations, book.MaxChange) = (int.Parse(parts[0], CultureInfo.InvariantCulture), double.Parse(parts[1], CultureInfo.InvariantCulture));
                    break;
                }
            case StepKind.Lotus:
                sheet.LotusEvaluation = step.Text == "on";
                break;
            case StepKind.Compatibility:
                book.CompatibilityVersion = step.Text == "1" ? 1 : 2;
                break;
            case StepKind.Value:
                {
                    var cell = CellRef.Parse(step.Target);
                    Set(cell.Row, cell.Column, Constant(step.Value));
                    break;
                }
            case StepKind.Block:
                {
                    var first = RangeRef.Parse(step.Target);
                    var block = step.Block!;
                    for (var r = 0; r < block.Length; r++)
                    {
                        for (var c = 0; c < block[r].Length; c++)
                        {
                            if (block[r][c] is { } item)
                                Set(first.Row + r, first.Column + c, Constant(item));
                        }
                    }
                    break;
                }
            case StepKind.Formula:
                {
                    var range = RangeRef.Parse(step.Target);
                    for (var r = range.Row; r <= range.LastRow; r++)
                    {
                        for (var c = range.Column; c <= range.LastColumn; c++)
                            sheet.SetDynamicFormula(r, c, Moved(Filed(sheet, step.Text, range.Row, range.Column), range, r, c));
                    }
                    break;
                }
            case StepKind.LegacyFormula:
                {
                    var range = RangeRef.Parse(step.Target);
                    for (var r = range.Row; r <= range.LastRow; r++)
                    {
                        for (var c = range.Column; c <= range.LastColumn; c++)
                            sheet.SetFormula(r, c, Moved(Filed(sheet, step.Text, range.Row, range.Column), range, r, c));
                    }
                    break;
                }
            case StepKind.ArrayFormula:
                {
                    var range = RangeRef.Parse(step.Target);
                    sheet.SetArrayFormula(range, Filed(sheet, step.Text, range.Row, range.Column));
                }
                break;
            case StepKind.Format or StepKind.LocalFormat:
                {
                    // What CELL tells of a cell's look: its number format, alignment and protection. A code the engine
                    // does not take leaves the cell as it was, as Excel does with a code it refuses.
                    // As Excel has it in its file: an American code in the notation of Excel's language first, where a
                    // built-in format's code is that format.
                    var code = NumberFormat.FromLocal(step.Kind == StepKind.Format ? NumberFormat.FromAmerican(step.Text, book.Culture) : step.Text, book.Culture);
                    if (code == null)
                        break;
                    Each(step.Target, (r, c) =>
                    {
                        try
                        {
                            sheet.SetNumberFormat(r, c, code);
                        }
                        catch (FormatException)
                        {
                        }
                    });
                    break;
                }
            case StepKind.Align:
                {
                    var align = Alignment.Read(step.Text)!;
                    var look = new CellAlignment
                    {
                        Horizontal = (HorizontalAlignment)Array.IndexOf(Alignment.Kinds, align.Horizontal),
                        Indent = align.Indent, ShrinkToFit = align.Shrink, WrapText = align.Wrap,
                        TextRotation = align.Stacked ? 255 : align.Rotate >= 0 ? align.Rotate : 90 - align.Rotate,
                    };
                    Each(step.Target, (r, c) => sheet.SetLook(r, c, look, null));
                    break;
                }
            case StepKind.Unlocked:
                Each(step.Target, (r, c) => sheet.SetLook(r, c, null, new CellProtection { Locked = false }));
                break;
            case StepKind.Name:
                book.Names.Set(step.Target, Filed(sheet, step.Text, 0, 0), step.Local ? sheet : null);
                break;
            case StepKind.Table:
                SortFilterSteps.Apply(book, sheet, step);
                break;
            case StepKind.GoalSeek:
                // Excel answered, so a refusal here (a formula the engine cannot calculate yet) shows in the answers.
                try
                {
                    sheet.GoalSeek(step.Target, (double)step.Value!, step.Text);
                }
                catch (InvalidOperationException)
                {
                }
                break;
            case StepKind.DataTable:
                {
                    var inputs = step.Text.Split(',');
                    sheet.SetDataTable(step.Target, inputs[0].Length > 0 ? inputs[0] : null, inputs[1].Length > 0 ? inputs[1] : null);
                    break;
                }
            case StepKind.Merge:
                sheet.Merge(step.Target);
                break;
            case StepKind.Hide when char.IsLetter(step.Target[0]):
                {
                    var columns = step.Target.Split(':').Select(c => CellRef.Parse(c + "1").Column).ToList();
                    sheet.HideColumns(columns[0], columns[1]);
                    break;
                }
            case StepKind.Hide:
                {
                    var rows = step.Target.Split(':');
                    for (var r = int.Parse(rows[0], CultureInfo.InvariantCulture); r <= int.Parse(rows[1], CultureInfo.InvariantCulture); r++)
                        sheet.Cells.EnsureRow(r - 1).Flags |= FreeSlate.Xlsx.Cells.RowFlags.Hidden;
                    break;
                }
            case StepKind.Sort or StepKind.Filter or StepKind.ShowAll or StepKind.Reapply or StepKind.Unfilter or StepKind.Advanced or StepKind.Operation:
                SortFilterSteps.Apply(book, sheet, step);
                break;
            case StepKind.Make:
                LookSteps.Apply(book, sheet, step);
                break;
        }
    }

    /// <summary>Does something for each cell of a cell's or a range's name.</summary>
    static void Each(string target, Action<int, int> action)
    {
        var range = RangeRef.Parse(target);
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                action(r, c);
        }
    }

    /// <summary>A formula given for a range reads in each cell as filled from the range's first cell.</summary>
    static string Moved(string formula, RangeRef range, int row, int column)
    {
        if (row == range.Row && column == range.Column)
            return formula;
        var parts = FormulaParser.Parse(formula[1..], range.Row, range.Column);
        return "=" + FormulaWriter.Write(parts, row, column);
    }

    static CellValue Constant(object? value) => value switch
    {
        double number => CellValue.From(number),
        string text => CellValue.From(text),
        bool logical => CellValue.From(logical),
        CellError error => CellValue.From(error),
        _ => CellValue.Empty,
    };

    static (Outcome, string) Ask(Workbook book, Worksheet sheet, Step step, JsonElement answer, Dictionary<string, int> missing, bool localKnown)
    {
        var target = RangeRef.Parse(step.Target);
        var text = Filed(sheet, step.Text, target.Row, target.Column);
        var parts = FormulaParser.TryParse(text[1..], target.Row, target.Column);
        if (parts == null)
            return (Outcome.Unread, "the formula is not read");
        var kind = step.Mode switch { QuestionMode.Legacy => FormulaKind.Plain, QuestionMode.Array => FormulaKind.Array, _ => FormulaKind.Dynamic };
        Display(book, sheet, step, text, target, answer, localKnown);
        // A name that is no function of Excel's leaves #NAME? in the cell, as Excel does: the workbook calculated shows it.
        if (book.Calculator.Evaluate(parts, sheet, target.Row, target.Column, kind, kind == FormulaKind.Array ? target : null, out var lacking) == null
            && (lacking == null || !plainName.IsMatch(lacking) || Functions.Find(lacking) != null || book.Names.Find(lacking, sheet) != null))
        {
            missing[lacking ?? "?"] = missing.GetValueOrDefault(lacking ?? "?") + 1;
            return (Outcome.NotCalculated, lacking ?? "?");
        }
        var filled = target;
        try
        {
            // As Excel was asked: the formula entered into its cell, the workbook calculated, the cells read.
            Clear(sheet, target);
            switch (step.Mode)
            {
                case QuestionMode.Array: sheet.SetArrayFormula(target, text); break;
                case QuestionMode.Legacy: sheet.SetFormula(target.Row, target.Column, text); break;
                default: sheet.SetDynamicFormula(target.Row, target.Column, text); break;
            }
            book.Calculate();
            if (step.Mode != QuestionMode.Array)
                filled = sheet.ArrayRange(target.Row, target.Column) ?? target;

            // Excel's answer: one value, or rows and columns of them.
            var (rows, columns) = answer.TryGetProperty("rows", out var r) ? (r.GetInt32(), answer.GetProperty("columns").GetInt32()) : (1, 1);
            var expected = answer.GetProperty("v");
            if (rows != filled.Rows || columns != filled.Columns)
                return (Outcome.Different, $"Excel {rows}x{columns} {Shown(expected)}, engine {filled.Rows}x{filled.Columns} {Shown(sheet, filled)}");
            // The time of day is the one thing the two cannot agree on to the second: Excel answered while the questions were asked, the engine's clock stands at the end.
            var clock = step.Text.Contains("NOW(", StringComparison.OrdinalIgnoreCase);
            // Random numbers drawn agree by chance only: where both drew a number the item is not held against Excel's
            // (the same draw would come and go from run to run).
            var random = randomized.IsMatch(step.Text);
            var (worst, drawn, apart, first) = (Outcome.Same, false, 0, "");
            for (var i = 0; i < rows * columns; i++)
            {
                var theirs = rows * columns == 1 && expected.ValueKind != JsonValueKind.Array ? expected : expected[i];
                var mine = sheet[filled.Row + i / columns, filled.Column + i % columns];
                var outcome = Compare(theirs, mine, clock ? 0.02 : 0);
                if (random && theirs.ValueKind == JsonValueKind.Number && mine.IsNumber)
                {
                    drawn = true;
                    continue;
                }
                if (outcome == Outcome.Same)
                    continue;
                if (apart++ == 0 && rows * columns > 1)
                    first = $"item {i + 1}: Excel {theirs.GetRawText()}, engine {(mine.IsNumber ? mine.Number.ToString("R", CultureInfo.InvariantCulture) : mine.ToString())}; ";
                if (outcome > worst)
                    worst = outcome;
            }
            if (worst == Outcome.Same && drawn)
            {
                missing["random numbers"] = missing.GetValueOrDefault("random numbers") + 1;
                return (Outcome.NotCalculated, "random numbers");
            }
            if (worst != Outcome.Different && Rich(sheet, filled, answer) is { } otherwise)
                return (Outcome.Different, otherwise);
            var count = rows * columns > 1 ? $"{apart} of {rows * columns} items, " : "";
            return (worst, worst == Outcome.Same ? "" : $"{count}{first}Excel {Shown(expected)}, engine {Shown(sheet, filled)}");
        }
        finally
        {
            // The next question finds the sheet as the lines before left it.
            Clear(sheet, filled.Union(target));
            if (book.Iterate)
                book.Calculate();
        }
    }

    /// <summary>How the rich values among the results differ from Excel's: which cells hold one, and what these show; null where they do not.</summary>
    static string? Rich(Worksheet sheet, RangeRef filled, JsonElement answer)
    {
        var told = answer.TryGetProperty("rich", out var rich);
        for (var i = 0; i < filled.Count; i++)
        {
            var theirs = !told ? null : rich.ValueKind == JsonValueKind.Array ? rich[i].GetString() : rich.GetString();
            var mine = SortFilterSteps.RichText(sheet, filled.Row + i / filled.Columns, filled.Column + i % filled.Columns);
            // The older answers do not tell that an error is one of the newer, rich ones; a column was too narrow for others.
            if (theirs != mine && !(theirs is ['#', ..] && theirs.Trim('#').Length == 0 && mine != null) && !(!told && sheet[filled.Row + i / filled.Columns, filled.Column + i % filled.Columns].Error >= CellError.Spill))
                return $"{(filled.Count > 1 ? $"item {i + 1}: " : "")}Excel's rich value shows {theirs ?? "(none)"}, the engine's {mine ?? "(none)"}";
        }
        return null;
    }

    /// <summary>
    /// A formula of the questions, typed in English as Excel was given it, as a file writes it: taken as the engine
    /// takes a typed formula, every at sign kept; where it is no formula to that (a question about what Excel refuses),
    /// only with the prefixes of the newer functions.
    /// </summary>
    static string Filed(Worksheet sheet, string text, int row, int column)
    {
        try
        {
            return sheet.ForFile(text, row, column);
        }
        catch (FormatException e)
        {
            takenRefused.Add($"{text}  ({e.Message})");
            return Filed(text);
        }
    }

    /// <summary>
    /// A formula of the questions with the prefix files give the newer functions (Excel takes CONCAT( in a file for a
    /// function it does not know). Text in quotes stays as it is.
    /// </summary>
    static string Filed(string text)
    {
        if (!text.Contains('('))
            return text;
        var filed = new System.Text.StringBuilder(text.Length + 16);
        var (start, quoted) = (0, false);
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] != '"')
                continue;
            var piece = text[start..i];
            filed.Append(quoted ? piece : called.Replace(piece, m => TypedFormula.Stored(m.Value)));
            if (i < text.Length)
                filed.Append('"');
            (quoted, start) = (!quoted, i + 1);
        }
        return filed.ToString();
    }

    /// <summary>A name before an opening parenthesis that is no part of another name, sheet or reference.</summary>
    static readonly System.Text.RegularExpressions.Regex called = new(@"(?<![\w.\]!$'])[A-Za-z][A-Za-z0-9_.]*(?=\()");

    /// <summary>What the engine names as missing where it is a name: a function nobody knows.</summary>
    static readonly System.Text.RegularExpressions.Regex plainName = new(@"^[A-Za-z_\\][A-Za-z0-9_.]*$");

    /// <summary>A formula that draws random numbers.</summary>
    static readonly System.Text.RegularExpressions.Regex randomized = new(@"(?<![\w.])RAND(BETWEEN|ARRAY)?\s*\(", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    /// <summary>Holds the formula as the engine shows it against Excel's display: in English, and in the language Excel was asked in.</summary>
    static void Display(Workbook book, Worksheet sheet, Step step, string text, RangeRef target, JsonElement answer, bool localKnown)
    {
        if (!answer.TryGetProperty("f", out _))
            return;
        try
        {
            Clear(sheet, target);
            switch (step.Mode)
            {
                case QuestionMode.Array: sheet.SetArrayFormula(target, text); break;
                case QuestionMode.Legacy: sheet.SetFormula(target.Row, target.Column, text); break;
                default: sheet.SetDynamicFormula(target.Row, target.Column, text); break;
            }
            foreach (var (property, culture) in new[] { ("f", Culture.EnUS), ("fl", book.Culture) })
            {
                if (!answer.TryGetProperty(property, out var theirs) || theirs.GetString() is not { } shown)
                    continue;
                var mine = sheet.Shown(target.Row, target.Column, culture, braces: false);
                if (mine == shown)
                    shownSame++;
                else
                    shownOtherwise.Add($"{step.Source}\n      Excel  {shown}\n      engine {mine}");
            }
            // The formula typed as Excel shows it to its user: taken by the engine, it reads again as it was typed, in
            // both languages, but for the few Excel shows and does not take back, which the engine has to refuse. Where the
            // answers do not say how it reads in Excel's language, it is typed in English.
            if (step.Mode != QuestionMode.Array && answer.GetProperty("f").GetString() is { } english)
            {
                var (typed, language) = answer.TryGetProperty("fl", out var local) && local.GetString() is { } own ? (own, book.Culture)
                    : (english, localKnown ? book.Culture : Culture.EnUS);
                var refused = Languages.NamesIn.Of(sheet.Formula(target.Row, target.Column)!).Refused(language, name => book.Names.Find(name, sheet) != null);
                Clear(sheet, target);
                string again, againEnglish;
                var before = book.Culture;
                book.Culture = language;
                try
                {
                    sheet.SetFormulaLocal(target.Row, target.Column, typed);
                    again = sheet.FormulaLocal(target.Row, target.Column) ?? "";
                    againEnglish = sheet.Shown(target.Row, target.Column, Culture.EnUS, braces: false) ?? "";
                }
                catch (FormatException e)
                {
                    (again, againEnglish) = (e.Message, "");
                }
                finally
                {
                    book.Culture = before;
                }
                if (refused ? againEnglish.Length == 0 : again == typed && againEnglish == english)
                    takenSame++;
                else
                    takenOtherwise.Add($"{step.Source}\n      typed  {typed}\n      engine {again}\n             {againEnglish}");
            }
        }
        finally
        {
            Clear(sheet, target);
        }
    }

    static void Clear(Worksheet sheet, RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                sheet[r, c] = CellValue.Empty;
        }
    }

    static Outcome Compare(JsonElement theirs, CellValue mine, double apart = 0)
    {
        switch (theirs.ValueKind)
        {
            case JsonValueKind.Number:
                {
                    if (!mine.IsNumber)
                        return Outcome.Different;
                    var (x, y) = (theirs.GetDouble(), mine.Number);
                    // Answers written before numbers were written exactly may name a number in digits that read back as
                    // its neighbour: the engine's number written the same way is the same number.
                    if (x.Equals(y) || x == y || theirs.GetRawText() == y.ToString("R", CultureInfo.InvariantCulture))
                        return Outcome.Same;
                    return Math.Abs(x - y) <= Math.Max(Math.Max(Math.Abs(x), Math.Abs(y)) * 1e-12, apart) ? Outcome.Close : Outcome.Different;
                }
            case JsonValueKind.String:
                return mine.IsText && (string.Equals(mine.Text, theirs.GetString(), StringComparison.Ordinal) || string.Equals(ReadCheck.Sound(mine.Text), theirs.GetString(), StringComparison.Ordinal))
                    ? Outcome.Same : Outcome.Different;
            case JsonValueKind.True:
            case JsonValueKind.False:
                return mine.IsLogical && mine.Logical == theirs.GetBoolean() ? Outcome.Same : Outcome.Different;
            case JsonValueKind.Null:
                return mine.IsEmpty ? Outcome.Same : Outcome.Different;
            case JsonValueKind.Object:
                return mine.IsError && theirs.TryGetProperty("e", out var error) && mine.Error.Text() == error.GetString() ? Outcome.Same : Outcome.Different;
            default:
                return Outcome.Different;
        }
    }

    static string Shown(JsonElement value)
    {
        var text = value.GetRawText();
        return text.Length > 160 ? text[..160] + "…" : text;
    }

    static string Shown(Worksheet sheet, RangeRef range)
    {
        var items = new List<string>();
        for (var i = 0; i < Math.Min(range.Count, 24); i++)
        {
            var item = sheet[range.Row + (int)(i / range.Columns), range.Column + (int)(i % range.Columns)];
            items.Add(item.Kind switch
            {
                ValueKind.Number => item.Number.ToString("R", CultureInfo.InvariantCulture),
                ValueKind.Text => JsonSerializer.Serialize(item.Text, QuestionsJson.Default.String),
                ValueKind.Logical => item.Logical ? "true" : "false",
                ValueKind.Error => $"{{\"e\":\"{item.Error.Text()}\"}}",
                _ => "null",
            });
        }
        return range.Count == 1 ? items[0] : "[" + string.Join(",", items) + (range.Count > 24 ? ",…" : "") + "]";
    }
}
