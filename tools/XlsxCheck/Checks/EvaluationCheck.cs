using System.Collections.Concurrent;
using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Checks;

/// <summary>
/// Works the formulas of the corpus out step by step (Worksheet.EvaluateSteps). Excel does that only in a dialog that
/// answers nobody, so the steps are held against the calculation: the formula as it stands after each step, typed into
/// the cell, still comes to the cell's value, the part to be worked out next lies in it, and the last step leaves the
/// value. `steps show` prints the steps of formulas given with it.
/// </summary>
public sealed class EvaluationCheck : ICheckCommand
{
    public string Name => "steps";

    public string Help => "steps [workbook…]          works the formulas of the corpus out step by step; steps show [A1=5…] =formula… prints the steps (--de in German)";

    /// <summary>How many formulas of different shape are taken of one workbook.</summary>
    const int Most = 400;

    public int Run(List<string> words, List<string> options)
    {
        if (words.FirstOrDefault() == "show")
            return Show(words.Skip(1).ToList(), options.Contains("--de") ? Culture.DeDE : Culture.EnUS);
        var names = words.Count > 0 ? words : Repo.Workbooks();
        var faults = new ConcurrentBag<string>();
        var (formulas, steps, held, blanks) = (0, 0, 0, 0);
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            Workbook book;
            try
            {
                book = Workbook.Open(Repo.File(name), Repo.Password(name));
                foreach (var sheet in book.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                return;
            }
            using (book)
            {
                // Calculated once; then nothing but the formula looked at, which reads what the cells hold.
                book.Clock = () => new DateTime(2026, 1, 2, 3, 4, 5);
                book.Culture = name.Length % 2 == 0 ? Culture.EnUS : Culture.DeDE;
                book.Calculator.Pinned = true;
                book.Calculate();
                book.Calculator.Frozen = true;
                var seen = new HashSet<string>();
                foreach (var sheet in book.Sheets)
                {
                    foreach (var cell in sheet.FilledCells())
                    {
                        if (seen.Count >= Most)
                            break;
                        if (!cell.HasFormula || sheet.Formula(cell.Row, cell.Column, ReferenceStyle.R1C1) is not { Length: < 4000 } text || !seen.Add(text))
                            continue;
                        var place = $"{name} {sheet.Name}!{new CellRef(cell.Row, cell.Column)}";
                        try
                        {
                            var evaluation = sheet.EvaluateSteps(cell.Row, cell.Column);
                            Interlocked.Increment(ref formulas);
                            if (Fault(book, evaluation, ref steps, ref held, ref blanks) is { } fault)
                                faults.Add($"{place} {evaluation.Formula}: {fault}");
                        }
                        catch (Exception e) when (e is not OutOfMemoryException)
                        {
                            faults.Add($"{place} {text}: {e.GetType().Name} {ReadCheck.Short(e.Message)} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
                        }
                    }
                }
            }
        });
        var lines = faults.Order(StringComparer.Ordinal).ToList();
        Directory.CreateDirectory(Repo.Runs);
        File.WriteAllLines(Path.Combine(Repo.Runs, "steps.log"), lines);
        foreach (var fault in lines.Take(options.Contains("--verbose") ? lines.Count : 25))
            Console.WriteLine("  " + (fault.Length > 700 ? fault[..700] + " …" : fault));
        Console.WriteLine($"steps: {formulas} formulas in {steps} steps, {held} of the texts between calculated to the same value ({blanks} with an empty cell shown as 0), {faults.Count} otherwise; {clock.Elapsed.TotalSeconds:F1} s");
        return faults.IsEmpty ? 0 : 1;
    }

    static string? Fault(Workbook book, FormulaEvaluation evaluation, ref int steps, ref int held, ref int blanks)
    {
        var sheet = evaluation.Sheet;
        var (row, column) = (evaluation.Place.Row, evaluation.Place.Column);
        var wanted = evaluation.Computed;
        // The steps end with what the calculation gave the cell; a dynamic array that found no room is the exception.
        var kept = sheet[evaluation.Cell.Row, evaluation.Cell.Column];
        if (!book.Iterate && !Alike(Value.From(kept), Value.From(evaluation.Value)) && kept.Kind != ValueKind.Error)
            return $"comes to {evaluation.Value}, but the cell holds {kept}";
        var blank = false;
        for (var count = 0; !evaluation.IsDone; count++)
        {
            if (count > 20_000)
                return "no end";
            var (before, start, length) = (evaluation.Text, evaluation.Start, evaluation.Length);
            if (start < 1 || length < 1 || start + length > before.Length)
                return $"step {count}: part {start}, {length} of {before}";
            var part = evaluation.Part;
            blank |= evaluation.Cells is { } cells && HasBlank(cells) || Inexact(evaluation.PartValue);
            // The text as it stands still comes to the formula's value.
            if (count > 0 && count < 60 && wanted is { } value && !blank && !before.Contains('…'))
            {
                if (TypedText(before, sheet, row, column) is not { } parts)
                    return $"step {count}: no formula: {before}";
                var kind = evaluation.Entered == FormulaKind.Plain ? FormulaKind.Dynamic : evaluation.Entered;
                var got = book.Calculator.Evaluate(parts, sheet, row, column, kind, evaluation.Filled, out _);
                if (got is { } other && !Alike(value, other))
                    return $"step {count}: {before} is {Text(other)}, not {Text(value)}";
                if (got != null)
                    Interlocked.Increment(ref held);
            }
            else if (blank)
                Interlocked.Increment(ref blanks);
            evaluation.Evaluate();
            Interlocked.Increment(ref steps);
            if (evaluation.Text == before && !evaluation.IsDone && evaluation.Start == start && evaluation.Length == length)
                return $"step {count}: nothing changed: {before} ({part})";
        }
        return null;
    }

    static ParsedFormula? TypedText(string text, Worksheet sheet, int row, int column)
    {
        var parts = FormulaParser.TryParse(text[1..], row, column, Syntax.Typed(sheet.Workbook.Culture, sheet.Workbook.ReferenceStyle == ReferenceStyle.R1C1));
        // Another workbook is shown by its path and calculated by its number.
        return parts == null || !text.Contains('[') ? parts : FormulaParser.TryParse(sheet.Workbook.Numbered(FormulaWriter.Write(parts, row, column), row, column), row, column);
    }

    /// <summary>An empty cell is shown as 0, which a formula may treat otherwise.</summary>
    static bool HasBlank(SheetRange cells)
    {
        for (var row = cells.Range.Row; row <= Math.Min(cells.Range.LastRow, cells.Range.Row + 200); row++)
        {
            for (var column = cells.Range.Column; column <= Math.Min(cells.Range.LastColumn, cells.Range.Column + 50); column++)
            {
                if (cells.Sheet[row, column].Kind == ValueKind.Empty)
                    return true;
            }
        }
        return false;
    }

    /// <summary>What a formula cannot say as exactly as the calculation has it, or not at all: numbers beyond fifteen digits, errors nobody can type.</summary>
    static bool Inexact(string value) =>
        value.Contains("E+", StringComparison.Ordinal) || value.Count(char.IsAsciiDigit) >= 15 && !value.Contains('.') && !value.Contains(',')
        || value.Contains("#CALC!", StringComparison.Ordinal) || value.Contains("#SPILL!", StringComparison.Ordinal) || value.Contains("#KALK!", StringComparison.Ordinal);

    static bool Alike(in Value one, in Value other)
    {
        if (one.IsArray || other.IsArray)
        {
            var (a, b) = (one.IsArray ? one.Array : null, other.IsArray ? other.Array : null);
            var (rows, columns) = (Math.Max(a?.Rows ?? 1, b?.Rows ?? 1), Math.Max(a?.Columns ?? 1, b?.Columns ?? 1));
            for (var r = 0; r < Math.Min(rows, 50); r++)
            {
                for (var c = 0; c < Math.Min(columns, 20); c++)
                {
                    if (!Alike(Evaluator.Finish(a != null ? a.Spread(r, c) : one), Evaluator.Finish(b != null ? b.Spread(r, c) : other)))
                        return false;
                }
            }
            return true;
        }
        if (one.IsNumber && other.IsNumber)
            return Math.Abs(one.Number - other.Number) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(one.Number), Math.Abs(other.Number)));
        return one.Same(other);
    }

    static string Text(in Value value) => value.IsArray ? $"{value.Array.Rows}x{value.Array.Columns} {value.Array.First.ToCell()}…" : value.ToCell().ToString() ?? "";

    static int Show(List<string> words, Culture culture)
    {
        using var book = Workbook.Create();
        book.Culture = culture;
        var sheet = book.Sheets[0];
        foreach (var word in words.Where(w => !w.StartsWith('=')))
        {
            var at = word.IndexOf('=');
            sheet.Enter(word[..at], word[(at + 1)..]);
        }
        foreach (var formula in words.Where(w => w.StartsWith('=')))
        {
            sheet.SetDynamicFormula("J5", formula);
            var evaluation = sheet.EvaluateSteps("J5");
            while (!evaluation.IsDone)
            {
                Console.WriteLine($"  {evaluation.Text}");
                Console.WriteLine($"  {new string(' ', evaluation.Start)}{new string('^', Math.Max(1, evaluation.Length))} {evaluation.PartValue}{(evaluation.Cells is { } cells ? "   " + cells : "")}");
                evaluation.Evaluate();
            }
            Console.WriteLine($"  {evaluation.Text}\n");
        }
        return 0;
    }
}
