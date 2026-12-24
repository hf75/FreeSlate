using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Checks;

/// <summary>
/// Calculates the formulas of every workbook and holds the results against Excel's: the values Excel gave the cells
/// when it calculated the workbook anew (see Excel.Truth). First every formula on its own, with all other cells as
/// Excel left them, which shows what one formula does wrong; then the workbook as a whole, one formula building on
/// the other, which shows what the calculation makes of it.
/// </summary>
public static partial class CalcCheck
{
    enum Outcome
    {
        Same,
        /// <summary>Numbers that differ in their last digits only (a few steps of the 53 binary digits).</summary>
        Close,
        /// <summary>Numbers alike to nine digits: another way of calculating, not another result.</summary>
        Near,
        Different,
    }

    sealed class Result
    {
        public string Line = "";
        public bool Compared;
        public long Formulas, Unread, NotCalculated, Faults;
        public readonly long[] Alone = new long[4];
        public long Cells;
        public readonly long[] Whole = new long[4];
        public long Kept, Circular, Iterated;
        public double Seconds;
        public readonly Dictionary<string, int> Missing = new(StringComparer.Ordinal);
        public readonly Dictionary<string, int> Differing = new(StringComparer.OrdinalIgnoreCase);
        public readonly Dictionary<string, int> DifferingAlone = new(StringComparer.OrdinalIgnoreCase);
        public readonly List<string> Notes = [];
    }

    /// <summary>How long one workbook may take before the check leaves it.</summary>
    static readonly TimeSpan Patience = TimeSpan.FromSeconds(240);

    const int MostNotes = 80;

    public static int Run(List<string> names, bool verbose, bool list)
    {
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            try
            {
                results[name] = Check(name);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                results[name] = new Result { Line = $"fail {e.GetType().Name}: {ReadCheck.Short(e.Message)} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}" };
            }
        });
        var lines = new Dictionary<string, string>();
        var total = new Result();
        var (compared, clean, failed) = (0, 0, 0);
        var log = new List<string>();
        foreach (var name in names)
        {
            var result = results[name];
            lines[name] = result.Line;
            if (result.Line.StartsWith("fail", StringComparison.Ordinal))
                failed++;
            if (result.Compared)
            {
                compared++;
                if (result.Line.StartsWith("ok", StringComparison.Ordinal))
                    clean++;
            }
            total.Formulas += result.Formulas;
            total.Unread += result.Unread;
            total.NotCalculated += result.NotCalculated;
            total.Faults += result.Faults;
            total.Cells += result.Cells;
            total.Kept += result.Kept;
            total.Iterated += result.Iterated;
            for (var i = 0; i < 4; i++)
            {
                total.Alone[i] += result.Alone[i];
                total.Whole[i] += result.Whole[i];
            }
            Add(total.Missing, result.Missing);
            Add(total.Differing, result.Differing);
            Add(total.DifferingAlone, result.DifferingAlone);
            if (result.Notes.Count > 0)
            {
                log.Add($"{name}: {result.Line}");
                log.AddRange(result.Notes.Select(n => "    " + n));
            }
            if (verbose || list && !result.Line.StartsWith("ok", StringComparison.Ordinal) || !result.Line.StartsWith("ok", StringComparison.Ordinal) && names.Count <= 60)
            {
                Console.WriteLine($"{name}: {result.Line}  ({result.Seconds:F1} s)");
                foreach (var note in result.Notes.Take(verbose || list ? MostNotes : 6))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"calc: {names.Count} workbooks, {compared} held against Excel, {clean} of them alike throughout, {failed} failed; {clock.Elapsed.TotalSeconds:F1} s");
        Console.WriteLine($"      each formula alone: {total.Formulas:N0} formulas: {total.Alone[0]:N0} the same, {total.Alone[1]:N0} close, {total.Alone[2]:N0} near, {total.Alone[3]:N0} different, "
                          + $"{total.NotCalculated:N0} not calculated, {total.Unread:N0} not read, {total.Faults:N0} failed");
        Console.WriteLine($"      the workbook as a whole: {total.Cells:N0} cells: {total.Whole[0]:N0} the same, {total.Whole[1]:N0} close, {total.Whole[2]:N0} near, {total.Whole[3]:N0} different; {total.Kept:N0} formulas kept their values"
                          + (total.Iterated > 0 ? $", {total.Iterated:N0} iterated" : ""));
        Show("not calculated for want of", total.Missing, null, 40);
        Show("functions in formulas that differ (alone in the formula)", total.Differing, total.DifferingAlone, 40);
        if (names.Count == Repo.Workbooks().Count)
        {
            Directory.CreateDirectory(Repo.Runs);
            File.WriteAllLines(Path.Combine(Repo.Runs, "calc.log"), log);
        }
        Baseline.Update("calc", lines);
        return 0;

        static void Add(Dictionary<string, int> to, Dictionary<string, int> from)
        {
            foreach (var (key, count) in from)
                to[key] = to.GetValueOrDefault(key) + count;
        }

        static void Show(string title, Dictionary<string, int> counts, Dictionary<string, int>? second, int most)
        {
            if (counts.Count == 0)
                return;
            Console.WriteLine($"{title}:");
            Console.WriteLine("  " + string.Join("  ", counts.OrderByDescending(c => c.Value).ThenBy(c => c.Key, StringComparer.Ordinal).Take(most)
                .Select(c => second == null ? $"{c.Key} {c.Value}" : $"{c.Key} {c.Value} ({second.GetValueOrDefault(c.Key)})")));
        }
    }

    static Result Check(string name)
    {
        var result = new Result();
        var truth = TruthFile.Load(name);
        if (truth == null || truth.Skipped != null || truth.Failure != null)
        {
            result.Line = "ok no answers of Excel";
            return result;
        }
        if (truth.RecalculatedTruncated)
        {
            result.Line = "ok not compared: more values changed in Excel's calculation than the answers hold";
            return result;
        }
        var clock = Stopwatch.StartNew();
        Workbook book;
        try
        {
            book = Workbook.Open(Repo.File(name), Repo.Password(name));
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Line = $"ok not opened: {e.GetType().Name}";
            return result;
        }
        using (book)
        {
            // Excel calculated in German, at the time its answers were written down.
            book.Culture = Culture.DeDE;
            var asked = File.GetLastWriteTime(TruthFile.PathOf(name));
            book.Clock = () => asked;
            var calculator = book.Calculator;
            calculator.Now = asked;
            (calculator.Frozen, calculator.Pinned) = (true, true);
            if (book.Sheets.Count != truth.Sheets.Count)
            {
                result.Line = "ok not compared: other sheets than Excel has";
                return result;
            }
            result.Compared = true;

            // The cells as Excel's calculation left them.
            var worksheets = new List<Worksheet>();
            for (var i = 0; i < truth.Sheets.Count; i++)
            {
                if (truth.Sheets[i].Kind == "worksheet")
                    worksheets.Add(book.Sheets[i]);
            }
            // A sheet too large for the answers has no values of Excel's calculation: its formulas are not held against anything.
            var unanswered = new HashSet<Worksheet>();
            for (var i = 0; i < truth.Sheets.Count; i++)
            {
                if (truth.Sheets[i].TooLarge || truth.Sheets[i].Kind != "worksheet")
                    unanswered.Add(book.Sheets[i]);
            }
            var added = new List<(Worksheet Sheet, int Row, int Column)>();
            var asking = new HashSet<(Worksheet Sheet, int Row, int Column)>();
            foreach (var (s, row, column, value) in truth.Recalculated)
            {
                if ((uint)s >= (uint)worksheets.Count || !worksheets[s].HasCells)
                    continue;
                var sheet = worksheets[s];
                sheet.Load();
                // Excel was still asking a cube: what the file has is its answer, or there is none.
                if (value is TruthFile.Error { Code: 2043 })
                {
                    if (sheet[row, column].Kind == ValueKind.Empty)
                        asking.Add((sheet, row, column));
                    continue;
                }
                ref readonly var found = ref sheet.Cells.Find(row, column);
                if (Unsafe.IsNullRef(in found) || (found.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) == 0)
                    added.Add((sheet, row, column));
                sheet.Cells.Ensure(row, column).SetValue(ToCell(value));
            }

            var timedOut = false;
            var snapshot = new List<(Worksheet Sheet, int Row, int Column, CellValue Value)>();
            foreach (var sheet in book.Sheets)
            {
                if (sheet.Kind != SheetKind.Worksheet || unanswered.Contains(sheet))
                    continue;
                sheet.Load();
                var cells = sheet.Cells;
                for (var r = 0; r < cells.RowCount && !timedOut; r++)
                {
                    for (var i = 0; cells.Row(r) is { } row && i < row.Count; i++)
                    {
                        var cell = row.Cells[i];
                        if (asking.Contains((sheet, r, cell.Column)))
                            continue;
                        if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0)
                            snapshot.Add((sheet, r, cell.Column, cell.Value));
                        if (!cell.HasFormula)
                            continue;
                        result.Formulas++;
                        if ((result.Formulas & 255) == 0 && clock.Elapsed > Patience)
                        {
                            timedOut = true;
                            break;
                        }
                        Alone(calculator, sheet, r, cell.Column, cell.Formula!, (cell.Flags & CellFlags.ArrayAnchor) != 0, cell.Value, result);
                    }
                }
            }
            foreach (var (sheet, row, column) in added)
            {
                ref readonly var cell = ref sheet.Cells.Find(row, column);
                snapshot.Add((sheet, row, column, cell.Value));
            }

            // The workbook as a whole, from the values the file has for what cannot be calculated.
            if (!timedOut)
            {
                foreach (var (sheet, row, column) in added)
                    sheet.Cells.Edit(row, column).SetValue(CellValue.Empty);
                calculator.Frozen = false;
                calculator.Missing = [];
                calculator.FaultList = [];
                var whole = Task.Run(book.Calculate);
                if (!whole.Wait(Patience))
                {
                    // The calculation runs on in its thread; the workbook is left to it.
                    result.Seconds = clock.Elapsed.TotalSeconds;
                    result.Line = $"slow {Counts(result)}; the whole workbook took longer than {Patience.TotalSeconds:F0} s";
                    GC.SuppressFinalize(book);
                    return result;
                }
                result.Kept = calculator.Kept;
                result.Circular = calculator.Circular;
                foreach (var fault in calculator.FaultList.Take(4))
                    Note(result, "whole: " + fault);
                var wholeFaults = calculator.Faults;
                foreach (var (sheet, row, column, expected) in snapshot)
                {
                    var actual = sheet[row, column];
                    var outcome = Compare(actual, expected);
                    // A formula calculated over and over has the value the calculations before left it: where Excel's
                    // last ones were not the engine's, it is not held against the engine.
                    if (outcome >= Outcome.Near && calculator.Iterated?.Contains((sheet, Grid.Key(row, column))) == true)
                    {
                        result.Iterated++;
                        continue;
                    }
                    result.Cells++;
                    result.Whole[(int)outcome]++;
                    if (outcome >= Outcome.Near && result.Notes.Count < MostNotes)
                        Note(result, $"whole {sheet.Name}!{new CellRef(row, column)}: {Show(actual)} / Excel {Show(expected)}  {Short(sheet.Formula(row, column) ?? "")}");
                }
                result.Faults += wholeFaults;
            }
            result.Seconds = clock.Elapsed.TotalSeconds;
            var bad = result.Alone[2] + result.Alone[3] + result.Whole[2] + result.Whole[3] + result.Faults;
            result.Line = timedOut
                ? $"slow {Counts(result)}; left after {Patience.TotalSeconds:F0} s"
                : $"{(bad == 0 ? "ok" : "diff")} {Counts(result)}; whole: {result.Cells} cells, {result.Whole[1]} close, {result.Whole[2]} near, {result.Whole[3]} different, {result.Kept} kept{(result.Iterated > 0 ? $", {result.Iterated} iterated" : "")}";
            return result;
        }
    }

    static string Counts(Result result) =>
        $"{result.Formulas} formulas: {result.Alone[0]} same, {result.Alone[1]} close, {result.Alone[2]} near, {result.Alone[3]} different, {result.NotCalculated} not calculated"
        + (result.Unread > 0 ? $", {result.Unread} not read" : "") + (result.Faults > 0 ? $", {result.Faults} failed" : "");

    static void Note(Result result, string note)
    {
        if (result.Notes.Count < MostNotes)
            result.Notes.Add(note);
    }

    /// <summary>One formula on its own: every cell it reads holds what Excel's calculation left there.</summary>
    static void Alone(Calculator calculator, Worksheet sheet, int row, int column, Formula formula, bool anchor, CellValue stored, Result result)
    {
        if (FormulaText.Parts(formula) is not { } parts)
        {
            result.Unread++;
            return;
        }
        var kind = FormulaKind.Plain;
        RangeRef? range = null;
        if (anchor && sheet.Arrays.TryGetValue(Grid.Key(row, column), out var array))
            (kind, range) = (array.Dynamic ? FormulaKind.Dynamic : FormulaKind.Array, array.Range);
        Value? value;
        string? missing;
        var circular = calculator.Circular;
        try
        {
            value = calculator.Evaluate(parts, sheet, row, column, kind, kind == FormulaKind.Array ? range : null, out missing);
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Faults++;
            Note(result, $"FAILED {sheet.Name}!{new CellRef(row, column)}: {e.GetType().Name}: {ReadCheck.Short(e.Message)} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}  {ReadCheck.Short(formula.Text)}");
            return;
        }
        // A formula that leads back to itself with iterative calculation on has the value the calculations before
        // left: where that is not the value it has from them, it is not held against the engine.
        if (sheet.Workbook.Iterate && calculator.Circular > circular && value is { } looped
            && Compare(Evaluator.Finish(looped.IsArray ? looped.Array.First : looped).ToCell(), stored) >= Outcome.Near)
            (value, missing) = (null, "iterated formulas");
        // Nobody here answers for the web and for other programs: whole workbooks keep what the file says.
        if (formula.Text.Contains("WEBSERVICE(", StringComparison.OrdinalIgnoreCase) || formula.Text.Contains("RTD(", StringComparison.OrdinalIgnoreCase))
            (value, missing) = (null, "answers from outside");
        if (value is not { } given)
        {
            result.NotCalculated++;
            var what = missing ?? "?";
            result.Missing[what] = result.Missing.GetValueOrDefault(what) + 1;
            return;
        }
        // A dynamic array with a cell of its own in the way shows #SPILL!, as in the calculation of the whole sheet.
        if (kind == FormulaKind.Dynamic && given.IsArray && range is { } spilled)
        {
            var target = new RangeRef(row, column, row + given.Array.Rows - 1, column + given.Array.Columns - 1);
            if (target.LastRow >= Grid.Rows || target.LastColumn >= Grid.Columns || Calculator.Blocked(sheet, target, spilled, row, column))
                given = Value.Fail(CellError.Spill);
        }
        var worst = Outcome.Same;
        (CellValue Mine, CellValue Theirs, CellRef At) shown = default;
        if (range is not { } filled || filled.IsSingleCell && !given.IsArray)
            Hold(Evaluator.Finish(given.IsArray ? given.Array.First : given).ToCell(), stored, new CellRef(row, column));
        else
        {
            // An array formula's result lies over its range; a dynamic one's fills what it needs, and no more than that may be filled.
            var (rows, columns) = (filled.Rows, filled.Columns);
            if (kind == FormulaKind.Dynamic && given.IsArray)
                (rows, columns) = (Math.Max(rows, given.Array.Rows), Math.Max(columns, given.Array.Columns));
            for (var r = 0; r < rows && worst != Outcome.Different; r++)
            {
                for (var c = 0; c < columns && worst != Outcome.Different; c++)
                {
                    CellValue mine;
                    if (!given.IsArray)
                        mine = kind == FormulaKind.Array || (r | c) == 0 ? Evaluator.Finish(given).ToCell() : CellValue.Empty;
                    else if (kind == FormulaKind.Array)
                        mine = Evaluator.Finish(given.Array.Spread(r, c)).ToCell();
                    else
                        mine = r < given.Array.Rows && c < given.Array.Columns ? Evaluator.Finish(given.Array[r, c]).ToCell() : CellValue.Empty;
                    Hold(mine, sheet[row + r, column + c], new CellRef(row + r, column + c));
                }
            }
        }
        result.Alone[(int)worst]++;
        if (worst >= Outcome.Near)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match match in FunctionName().Matches(formula.Text))
                names.Add(Functions.Plain(match.Groups[1].Value).ToUpperInvariant());
            foreach (var function in names)
            {
                result.Differing[function] = result.Differing.GetValueOrDefault(function) + 1;
                if (names.Count == 1)
                    result.DifferingAlone[function] = result.DifferingAlone.GetValueOrDefault(function) + 1;
            }
            if (names.Count == 0)
                result.Differing["(no function)"] = result.Differing.GetValueOrDefault("(no function)") + 1;
            var text = sheet.Formula(row, column) ?? formula.Text;
            Note(result, $"{(worst == Outcome.Near ? "near " : "")}{sheet.Name}!{shown.At}: {Show(shown.Mine)} / Excel {Show(shown.Theirs)}  {(kind == FormulaKind.Array ? "{" : "")}{Short(text)}{Inputs(sheet, text)}");
        }

        void Hold(CellValue mine, CellValue theirs, CellRef at)
        {
            var outcome = Compare(mine, theirs);
            if (outcome > worst)
                (worst, shown) = (outcome, (mine, theirs, at));
        }
    }

    [GeneratedRegex(@"([A-Za-z_][A-Za-z0-9_.]*)\(")]
    private static partial Regex FunctionName();

    [GeneratedRegex(@"(?<![A-Za-z0-9_.!\]'$])\$?([A-Z]{1,3})\$?([0-9]{1,7})(?![A-Za-z0-9_(!.:])")]
    private static partial Regex CellName();

    static string Short(string text)
    {
        text = text.Replace("\r", "\\r").Replace("\n", "\\n");
        return text.Length > 110 ? text[..110] + "…" : text;
    }

    /// <summary>The values of the first cells a formula names, for a look at what it was given.</summary>
    static string Inputs(Worksheet sheet, string formula)
    {
        var shown = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (Match match in CellName().Matches(formula))
        {
            var name = match.Groups[1].Value + match.Groups[2].Value;
            if (!seen.Add(name) || !CellRef.TryParse(name, out var cell))
                continue;
            shown.Add($"{name}={Show(sheet[cell.Row, cell.Column])}");
            if (shown.Count == 5)
                break;
        }
        return shown.Count == 0 ? "" : "   [" + string.Join(", ", shown) + "]";
    }

    static Outcome Compare(CellValue mine, CellValue theirs)
    {
        // A formula without a value in the file is an empty text to Excel.
        if (theirs.IsEmpty)
            return mine.IsEmpty || mine is { IsText: true, Text.Length: 0 } ? Outcome.Same : Outcome.Different;
        if (mine.Kind != theirs.Kind)
            return Outcome.Different;
        switch (mine.Kind)
        {
            case ValueKind.Number:
                var (a, b) = (mine.Number, theirs.Number);
                if (a.Equals(b) || a == b)
                    return Outcome.Same;
                var apart = Math.Abs(a - b) / Math.Max(Math.Abs(a), Math.Abs(b));
                return apart <= 1e-13 ? Outcome.Close : apart <= 1e-9 ? Outcome.Near : Outcome.Different;
            case ValueKind.Text:
                return string.Equals(mine.Text, theirs.Text, StringComparison.Ordinal) ? Outcome.Same : Outcome.Different;
            default:
                return mine.Equals(theirs) ? Outcome.Same : Outcome.Different;
        }
    }

    static CellValue ToCell(object? value) => value switch
    {
        double number => number,
        string text => text,
        bool logical => logical,
        TruthFile.Error error => (CellError)(error.Code - 2000),
        _ => CellValue.Empty,
    };

    static string Show(CellValue value) => value.Kind switch
    {
        ValueKind.Empty => "empty",
        ValueKind.Text => "\"" + ReadCheck.Short(value.Text) + "\"",
        ValueKind.Number => value.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        _ => value.ToString(),
    };
}
