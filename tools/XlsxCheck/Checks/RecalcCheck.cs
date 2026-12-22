using System.Collections.Concurrent;
using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the calculation of what changed against that of everything: cells of the corpus's workbooks are given other
/// values, emptied and given other formulas, the workbook calculates what that reaches, and then the whole, which must not
/// change a cell. The changes are drawn by lot, the same in every run.
/// </summary>
public static class RecalcCheck
{
    sealed class Result
    {
        public int Rounds, Differing, Circular;
        public double First, Again, All;
        public string? Line;
    }

    /// <param name="most">How many changes each workbook is given; another number draws others.</param>
    public static int Run(List<string> names, bool verbose, int most)
    {
        var clock = Stopwatch.StartNew();
        var results = new ConcurrentDictionary<string, Result>();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = Math.Max(1, Environment.ProcessorCount / 2) }, name =>
        {
            var result = new Result();
            try
            {
                Check(name, result, most);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                result.Line = $"{result.Line} {e.GetType().Name}: {ReadCheck.Short(e.Message)} {string.Join(" ", e.StackTrace?.Split('\n').Where(l => l.Contains("FreeSlate", StringComparison.Ordinal)).Take(6).Select(l => l.Trim().Split(" in ")[0]) ?? [])}";
                result.Differing++;
            }
            results[name] = result;
        });
        var lines = names.Where(n => results[n].Line != null).ToList();
        foreach (var name in verbose ? lines : lines.Take(40))
            Console.WriteLine($"  {name}: {results[name].Line}");
        var calculated = results.Values.Where(r => r.Rounds > 0).ToList();
        Console.WriteLine($"recalc: {calculated.Count} workbooks with formulas, {calculated.Sum(r => r.Rounds)} changes, {calculated.Sum(r => r.Circular)} of them with formulas that lead back to themselves; {results.Values.Sum(r => r.Differing)} otherwise; "
                          + $"{calculated.Sum(r => r.Again):F1} s for what changed, {calculated.Sum(r => r.All):F1} s for everything; {clock.Elapsed.TotalSeconds:F1} s");
        foreach (var (name, slow) in results.Where(r => r.Value.All > 0.2).OrderByDescending(r => r.Value.All).Take(verbose ? 30 : 8))
            Console.WriteLine($"  {slow.Again * 1000 / slow.Rounds,8:F1} ms instead of {slow.All * 1000 / slow.Rounds,8:F1} ms  {name}");
        return results.Values.Any(r => r.Differing > 0) ? 1 : 0;
    }

    static void Check(string name, Result result, int most)
    {
        Workbook book;
        try
        {
            book = Workbook.Open(Repo.File(name), Repo.Password(name));
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            return;
        }
        using (book)
        {
            try
            {
                foreach (var sheet in book.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is System.Xml.XmlException or InvalidDataException or FormatException)
            {
                return;
            }
            var asked = new DateTime(2026, 12, 1, 10, 30, 0);
            book.Clock = () => asked;
            book.Calculator.Pinned = true;
            var clock = Stopwatch.StartNew();
            book.Recalculate();
            result.First = clock.Elapsed.TotalSeconds;
            if (book.Calculator.Calculated == 0 || result.First > 8)
                return;
            var lot = new Random(name.Length * 31 + name[^6] + most);
            // Cells with a value or a formula, a few hundred of them in all sheets.
            var cells = new List<(Worksheet Sheet, int Row, int Column)>();
            foreach (var sheet in book.Sheets.Where(s => s.HasCells))
            {
                var every = Math.Max(1, sheet.Cells.RowCount / 60);
                for (var r = lot.Next(every); r < sheet.Cells.RowCount; r += every)
                {
                    if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                        continue;
                    foreach (var cell in row.Cells)
                        cells.Add((sheet, r, cell.Column));
                }
            }
            if (cells.Count == 0)
                return;
            var rounds = result.First > 1 ? most / 3 : most;
            // Formulas by lot lead back to themselves through a data table without anybody seeing it.
            var tables = book.Sheets.Any(s => s.DataTables.Count > 0);
            for (var round = 0; round < rounds; round++)
            {
                var done = new List<string>();
                for (var i = 0; i <= round % 3; i++)
                {
                    var (sheet, row, column) = cells[lot.Next(cells.Count)];
                    var kind = lot.Next(6) is var drawn && drawn == 4 && tables ? 0 : drawn;
                    try
                    {
                        switch (kind)
                        {
                            case 0 or 1:
                                sheet.SetValue(row, column, Math.Round(lot.NextDouble() * 1000, 2));
                                break;
                            case 2:
                                sheet.SetValue(row, column, "text " + lot.Next(9));
                                break;
                            case 3:
                                sheet.ClearCells(new RangeRef(row, column, row, column).ToMarkup(), CellClear.Contents);
                                break;
                            case 4:
                                {
                                    var (other, r, c) = cells[lot.Next(cells.Count)];
                                    sheet.SetFormula(row, column, $"SUM({Culture.EnUS.SheetName(other.Name)}!{new RangeRef(Math.Max(0, r - 3), c, r, c).ToMarkup()})+1");
                                    break;
                                }
                            default:
                                if (sheet.RowHidden(row)) sheet.ShowRows(row, row); else sheet.HideRows(row, row);
                                break;
                        }
                        done.Add($"{kind}:{sheet.Name}!{new CellRef(row, column)}");
                    }
                    catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException)
                    {
                    }
                }
                clock.Restart();
                book.Recalculate();
                result.Again += clock.Elapsed.TotalSeconds;
                result.Rounds++;
                var circular = book.Calculator.Circular;
                clock.Restart();
                var calculated = Differs(book);
                // What formulas give that lead back to themselves depends on where the calculation begins, in Excel as well.
                if (circular > 0)
                    result.Circular++;
                else if (calculated is { } difference)
                {
                    result.Differing++;
                    result.Line ??= $"{string.Join(", ", done)}: {difference}";
                }
                result.All += clock.Elapsed.TotalSeconds;
            }
        }
    }

    /// <summary>Calculates the whole workbook and says what that changes; null for nothing.</summary>
    public static string? Differs(Workbook book)
    {
        var before = new List<(Worksheet Sheet, int Row, int Column, CellValue Value)>();
        foreach (var sheet in book.Sheets.Where(s => s.HasCells && s.IsLoaded))
        {
            for (var r = 0; r < sheet.Cells.RowCount; r++)
            {
                if (sheet.Cells.Row(r) is not { } row)
                    continue;
                foreach (ref readonly var cell in row.Cells)
                {
                    if ((cell.Flags & (CellFlags.Formula | CellFlags.ArrayPart)) != 0)
                        before.Add((sheet, r, cell.Column, cell.Value));
                }
            }
        }
        book.Calculate();
        var (count, first) = (0, "");
        foreach (var (sheet, row, column, had) in before)
        {
            var now = sheet[row, column];
            if (now.Kind == had.Kind && (now.IsText ? now.Text == had.Text : now.Number.Equals(had.Number)))
                continue;
            if (count++ == 0)
                first = $"{sheet.Name}!{new CellRef(row, column)} {sheet.Formula(row, column)} was {Text(had)}, is {Text(now)}";
        }
        return count == 0 ? null : $"{count} cells: {first}";

        static string Text(CellValue value) => value.IsEmpty ? "nothing" : value.IsError ? CellErrors.Text(value.Error) : value.IsText ? $"'{value.Text}'" : value.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
    }
}
