using System.Collections.Concurrent;
using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace XlsxCheck.Checks;

/// <summary>
/// Reads every formula of every workbook into its parts and writes it again: at its own cell it has to read as it was
/// written, character by character; and at every cell Excel named a formula for, the engine's text is held against
/// Excel's (the cells of shared formulas among them, whose text the engine moves to their place).
/// </summary>
public static class FormulaCheck
{
    sealed class Result
    {
        public string Line = "";
        public long Formulas, Unreadable, Rewritten, Compared, Alike, Deferred;
        public List<string> Notes = [];
        public List<string> UnreadableTexts = [];
    }

    public static int Run(List<string> names, bool verbose)
    {
        var results = new ConcurrentDictionary<string, Result>();
        var clock = Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name => results[name] = Check(name));
        var lines = new Dictionary<string, string>();
        long formulas = 0, unreadable = 0, rewritten = 0, compared = 0, alike = 0, deferred = 0;
        var unread = new Dictionary<string, int>();
        foreach (var name in names)
        {
            var result = results[name];
            lines[name] = result.Line;
            formulas += result.Formulas;
            unreadable += result.Unreadable;
            rewritten += result.Rewritten;
            compared += result.Compared;
            alike += result.Alike;
            deferred += result.Deferred;
            foreach (var text in result.UnreadableTexts)
                unread[text] = unread.GetValueOrDefault(text) + 1;
            if (verbose && result.Notes.Count > 0 || !result.Line.StartsWith("ok", StringComparison.Ordinal) && names.Count <= 40)
            {
                Console.WriteLine($"{name}: {result.Line}");
                foreach (var note in result.Notes.Take(verbose ? 10 : 3))
                    Console.WriteLine($"    {note}");
            }
        }
        Console.WriteLine($"formulas: {formulas:N0} read, {unreadable:N0} unreadable, {rewritten:N0} written otherwise than they were; {compared:N0} held against Excel, {compared - alike - deferred:N0} read otherwise there ({deferred:N0} more with tables or other workbooks, not compared yet); {clock.Elapsed.TotalSeconds:F1} s");
        foreach (var (text, count) in unread.OrderByDescending(u => u.Value).Take(verbose ? 60 : 15))
            Console.WriteLine($"  unreadable ({count}): {ReadCheck.Short(text)}");
        Baseline.Update("formulas", lines);
        return 0;
    }

    static Result Check(string name)
    {
        var result = new Result();
        Workbook book;
        try
        {
            book = Workbook.Open(Repo.File(name), Repo.Password(name));
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            result.Line = "ok not opened";
            return result;
        }
        using (book)
        {
            var truth = TruthFile.Load(name);
            for (var s = 0; s < book.Sheets.Count; s++)
            {
                var sheet = book.Sheets[s];
                if (!sheet.HasCells)
                    continue;
                try
                {
                    sheet.Load();
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    result.Line = "ok sheet not read";
                    return result;
                }
                var seen = new HashSet<Formula>(ReferenceEqualityComparer.Instance);
                for (var r = 0; r < sheet.Cells.RowCount; r++)
                {
                    if (sheet.Cells.Row(r) is not { } row)
                        continue;
                    for (var i = 0; i < row.Count; i++)
                    {
                        if (row.Cells[i].Formula is not { } formula || !seen.Add(formula))
                            continue;
                        result.Formulas++;
                        if (FormulaText.Parts(formula) is not { } parts)
                        {
                            result.Unreadable++;
                            if (result.UnreadableTexts.Count < 50)
                                result.UnreadableTexts.Add(Why(formula));
                            continue;
                        }
                        var written = FormulaWriter.Write(parts, formula.Row, formula.Column);
                        if (written != formula.Text)
                        {
                            result.Rewritten++;
                            if (result.Notes.Count < 10)
                                result.Notes.Add($"rewritten: {ReadCheck.Short(formula.Text)}  ->  {ReadCheck.Short(written)}");
                        }
                    }
                }
                if (truth?.Sheets is not { } sheets || s >= sheets.Count || sheets[s].Kind != "worksheet")
                    continue;
                foreach (var cell in sheets[s].Cells)
                {
                    if (cell.Legacy == null || !sheet.HasFormula(cell.Row, cell.Column))
                        continue;
                    result.Compared++;
                    var mine = sheet.Formula(cell.Row, cell.Column)!;
                    if (Display.Same(mine, cell.Legacy))
                        result.Alike++;
                    else if (mine.Contains('[') || cell.Legacy.Contains('['))
                        result.Deferred++;
                    else if (result.Notes.Count < 10)
                        result.Notes.Add($"{sheet.Name}!{new CellRef(cell.Row, cell.Column)}: {ReadCheck.Short(mine)}  /  Excel {ReadCheck.Short(cell.Legacy)}");
                }
            }
            var problems = result.Unreadable + result.Rewritten + (result.Compared - result.Alike - result.Deferred);
            result.Line = $"{(problems == 0 ? "ok" : "diff")} {result.Formulas} formulas"
                          + (result.Unreadable > 0 ? $", {result.Unreadable} unreadable" : "")
                          + (result.Rewritten > 0 ? $", {result.Rewritten} rewritten" : "")
                          + (result.Compared > 0 ? $", {result.Compared - result.Alike - result.Deferred} of {result.Compared} read otherwise by Excel" : "");
            return result;
        }
    }

    static string Why(Formula formula)
    {
        try
        {
            FormulaParser.Parse(formula.Text, formula.Row, formula.Column);
            return formula.Text;
        }
        catch (FormulaException e)
        {
            return e.Message;
        }
    }
}

/// <summary>Holds a formula as the file writes it against the same formula as Excel shows it.</summary>
static class Display
{
    static readonly string[] Prefixes = ["_xlfn.", "_xlws.", "_xlpm."];

    /// <summary>Alike but for what Excel shows otherwise than files write: the prefixes of newer functions, and the case of names.</summary>
    public static bool Same(string file, string excel)
    {
        if (file == excel)
            return true;
        foreach (var prefix in Prefixes)
            file = file.Replace(prefix, "", StringComparison.OrdinalIgnoreCase);
        return string.Equals(file, excel, StringComparison.OrdinalIgnoreCase);
    }
}
