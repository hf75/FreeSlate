using System.Collections.Concurrent;
using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// Reads every workbook with the engine and holds what it reads against what Excel said (see Excel.Truth): the sheets
/// with their names and kinds, and for each worksheet every cell's stored value and whether it has a formula.
/// </summary>
public static class ReadCheck
{
    sealed class Result
    {
        public string Line = "";
        public long Cells, Wrong, Missing, Extra, FormulaFlags;
        public bool Opened, Compared;
        public List<string> Notes = [];
    }

    public static int Run(List<string> names, bool verbose)
    {
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => results[name] = Check(name));
        var lines = new Dictionary<string, string>();
        var (opened, failed, compared, clean) = (0, 0, 0, 0);
        long cells = 0, wrong = 0, missing = 0, extra = 0, flags = 0;
        foreach (var name in names)
        {
            var result = results[name];
            lines[name] = result.Line;
            if (result.Opened) opened++; else failed++;
            if (result.Compared)
            {
                compared++;
                if (result.Wrong + result.Missing + result.Extra + result.FormulaFlags == 0 && result.Line.StartsWith("ok", StringComparison.Ordinal))
                    clean++;
            }
            cells += result.Cells;
            wrong += result.Wrong;
            missing += result.Missing;
            extra += result.Extra;
            flags += result.FormulaFlags;
            if (verbose || !result.Line.StartsWith("ok", StringComparison.Ordinal) && names.Count <= 60)
            {
                Console.WriteLine($"{name}: {result.Line}");
                foreach (var note in result.Notes.Take(verbose ? 12 : 4))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"read: {names.Count} workbooks, {opened} opened, {failed} not; {compared} held against Excel, {clean} of them alike in every cell");
        Console.WriteLine($"      {cells:N0} cells compared: {wrong:N0} other values, {missing:N0} missing, {extra:N0} more than Excel has, {flags:N0} with or without a formula otherwise; {clock.Elapsed.TotalSeconds:F1} s");
        Baseline.Update("read", lines);
        return 0;
    }

    static Result Check(string name)
    {
        var result = new Result();
        var truth = TruthFile.Load(name);
        Workbook book;
        try
        {
            book = Workbook.Open(Repo.File(name), Repo.Password(name));
            foreach (var sheet in book.Sheets)
                _ = sheet.UsedRange;
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            // What Excel does not open either is no failure of the reader.
            var alike = truth is { Failure: not null };
            result.Opened = alike;
            result.Line = $"{(alike ? "ok" : "fail")} not opened{(alike ? ", nor by Excel" : "")}: {e.GetType().Name}: {Short(e.Message)}";
            return result;
        }
        using (book)
        {
            result.Opened = true;
            if (truth == null || truth.Skipped != null)
            {
                result.Line = $"ok opened, {book.Sheets.Count} sheets, no answers of Excel";
                return result;
            }
            if (truth.Failure != null)
            {
                result.Line = $"ok opened, {book.Sheets.Count} sheets; Excel did not: {Short(truth.Failure)}";
                return result;
            }
            result.Compared = true;
            var problems = new List<string>();
            if (book.Date1904 != truth.Date1904)
                problems.Add("date1904");
            if (book.Sheets.Count != truth.Sheets.Count)
                problems.Add($"sheets {book.Sheets.Count}/{truth.Sheets.Count}");
            for (var i = 0; i < Math.Min(book.Sheets.Count, truth.Sheets.Count); i++)
            {
                var (sheet, expected) = (book.Sheets[i], truth.Sheets[i]);
                if (sheet.Name != expected.Name)
                    problems.Add($"name '{sheet.Name}'/'{expected.Name}'");
                var kind = sheet.Kind switch { SheetKind.Worksheet => "worksheet", SheetKind.Chart => "chart", SheetKind.Macro => "macro", _ => "dialog" };
                if (kind != expected.Kind)
                    problems.Add($"kind of '{sheet.Name}' {kind}/{expected.Kind}");
                var visible = sheet.Visibility switch { SheetVisibility.Visible => -1, SheetVisibility.Hidden => 0, _ => 2 };
                if (visible != expected.Visible)
                    problems.Add($"visibility of '{sheet.Name}' {visible}/{expected.Visible}");
                if (expected.Kind != "worksheet" || expected.TooLarge || sheet.Kind != SheetKind.Worksheet)
                    continue;
                CompareCells(sheet, expected, result);
            }
            var counts = $"{result.Cells} cells";
            if (result.Wrong > 0) counts += $", {result.Wrong} other values";
            if (result.Missing > 0) counts += $", {result.Missing} missing";
            if (result.Extra > 0) counts += $", {result.Extra} more";
            if (result.FormulaFlags > 0) counts += $", {result.FormulaFlags} formula flags";
            if (problems.Count > 0) counts += "; " + string.Join(", ", problems.Take(4));
            result.Line = $"{(problems.Count + result.Wrong + result.Missing + result.Extra + result.FormulaFlags == 0 ? "ok" : "diff")} {counts}";
            return result;
        }
    }

    static void CompareCells(Worksheet sheet, TruthFile.Sheet expected, Result result)
    {
        var seen = new HashSet<long>();
        foreach (var cell in expected.Cells)
        {
            seen.Add(((long)cell.Row << 14) | (uint)cell.Column);
            result.Cells++;
            var value = sheet[cell.Row, cell.Column];
            var formula = sheet.HasFormula(cell.Row, cell.Column);
            if (!Same(value, cell.Value, cell.Formula != null))
            {
                if (value.IsEmpty && !formula)
                    result.Missing++;
                else
                    result.Wrong++;
                if (result.Notes.Count < 12)
                    result.Notes.Add($"{sheet.Name}!{new CellRef(cell.Row, cell.Column)}: {Show(value)} / Excel {Show(cell.Value)}{(cell.Formula != null ? "  " + Short(cell.Formula) : "")}");
            }
            // Excel names the formula of a dynamic array for every cell the array spills into; and a formula whose
            // value is its own text (FORMULATEXT of itself) the answers could not tell from a text.
            else if (!expected.FormulasHidden && formula != (cell.Formula != null) && !(cell.Formula != null && sheet.IsDynamicArray(cell.Row, cell.Column))
                     && !(formula && cell.Value is string shown && shown == sheet.Formula(cell.Row, cell.Column)))
            {
                result.FormulaFlags++;
                if (result.Notes.Count < 12)
                    result.Notes.Add($"{sheet.Name}!{new CellRef(cell.Row, cell.Column)}: formula {formula} / Excel {Short(cell.Formula ?? "none")}");
            }
        }
        foreach (var cell in sheet.FilledCells())
        {
            if (seen.Contains(((long)cell.Row << 14) | (uint)cell.Column))
                continue;
            // A text of no characters is a cell Excel calls empty.
            if (cell.Value is { IsText: true, Text.Length: 0 } && !cell.HasFormula)
                continue;
            result.Cells++;
            result.Extra++;
            if (result.Notes.Count < 12)
                result.Notes.Add($"{sheet.Name}!{cell.Cell}: {Show(cell.Value)}{(cell.HasFormula ? " (formula)" : "")} / Excel has nothing");
        }
    }

    /// <summary>Whether the engine read what Excel read. A formula without a value in the file is an empty text to Excel until it is calculated.</summary>
    static bool Same(CellValue value, object? expected, bool formula) => expected switch
    {
        null => value.IsEmpty || value is { IsText: true, Text.Length: 0 },
        double number => value.IsNumber && value.Number.Equals(number),
        string text => value.IsText && (value.Text == text || Sound(value.Text) == text) || text.Length == 0 && formula && value.IsEmpty,
        bool logical => value.IsLogical && value.Logical == logical,
        TruthFile.Error error => value.IsError && 2000 + (int)value.Error == error.Code,
        _ => false,
    };

    /// <summary>A text as the answers could carry it: half a surrogate pair cannot be written down and became the replacement character.</summary>
    internal static string Sound(string text)
    {
        var sound = new System.Text.StringBuilder(text.Length);
        for (var i = 0; i < text.Length; i++)
        {
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                sound.Append(text[i]).Append(text[++i]);
            else
                sound.Append(char.IsSurrogate(text[i]) ? '\uFFFD' : text[i]);
        }
        return sound.ToString();
    }

    static string Show(CellValue value) => value.Kind switch
    {
        ValueKind.Empty => "empty",
        ValueKind.Text => "\"" + Short(value.Text) + "\"",
        _ => value.ToString(),
    };

    static string Show(object? value) => value switch
    {
        null => "empty",
        string text => "\"" + Short(text) + "\"",
        double number => number.ToString("R", System.Globalization.CultureInfo.InvariantCulture),
        TruthFile.Error error => $"error {error.Code}",
        _ => value.ToString()!,
    };

    internal static string Short(string text)
    {
        text = text.Replace("\r", "\\r").Replace("\n", "\\n");
        return text.Length > 70 ? text[..70] + "…" : text;
    }
}
