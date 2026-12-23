using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;
using XlsxCheck.Checks;
using XlsxCheck.Excel;
using XlsxCheck.Make;

namespace XlsxCheck.Queries;

sealed partial class QueryCommand
{
    /// <summary>How long Excel is asked at a time, so that others have their turns.</summary>
    static readonly TimeSpan Portion = TimeSpan.FromSeconds(160);

    /// <summary>
    /// The workbooks the engine makes of the scripts about queries (questions/make/45 and 46), refreshed by both: Excel opens the
    /// file, each query gives its last row once more, everything is refreshed, and the file saved then has to say what the
    /// engine's says, which did the same with it.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static int Excel(List<string> filters, bool verbose)
    {
        var (results, clock) = (new SortedDictionary<string, string>(StringComparer.Ordinal), Stopwatch.StartNew());
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-queries-" + Environment.ProcessId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        var waiting = new Queue<(string Name, MakeBlock Block)>(MakeCheck.Scripts(["45-", "46-"])
            .SelectMany(s => MakeBlock.Read(s).Select(b => ($"{Path.GetFileNameWithoutExtension(s)}/{b.Name}", b))).Where(b => filters.Count == 0 || filters.Exists(f => b.Item1.Contains(f, StringComparison.OrdinalIgnoreCase))));
        try
        {
            while (waiting.Count > 0)
            {
                using var turn = new ExcelTurn();
                turn.WaitOne();
                ExcelSession? excel = null;
                var begun = clock.Elapsed;
                try
                {
                    while (clock.Elapsed - begun < Portion && waiting.TryDequeue(out var next))
                    {
                        var (name, block) = next;
                        var (_, file) = MakeEngine.Make(block);
                        if (Refreshed(file) is not { } mine)
                            continue;
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
                        try
                        {
                            // Once in a while Excel tells a refresh to be over whose rows it has not put down: it is asked again.
                            for (var time = 1; time <= 2 && results.GetValueOrDefault(name) != "ok"; time++)
                            {
                                var theirs = excel.Step(() => Refreshed(excel, file, folder));
                                results[name] = MakeCheck.Compare(name, MakeCheck.Compared(Said(theirs), block), MakeCheck.Compared(Said(mine), block), verbose && time == 2);
                            }
                        }
                        catch (Exception e) when (e is COMException or IOException or InvalidOperationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                        {
                            results[name] = "failed: " + e.Message;
                            Console.WriteLine($"{name}: {results[name]}");
                            if (excel.Broken)
                                excel = null;
                            else
                                excel.CloseAll();
                        }
                    }
                }
                finally
                {
                    excel?.Dispose();
                    turn.Release();
                }
            }
        }
        finally
        {
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"queries excel: {results.Values.Count(r => r == "ok")} of the engine's workbooks refreshed by Excel as by the engine, {results.Values.Count(r => r != "ok")} otherwise; {clock.Elapsed.TotalSeconds:F0} s");
        Baseline.Update("queries-excel", results);
        return 0;
    }

    /// <summary>What a file says but for the notes of queries, which Excel writes some time after a refresh.</summary>
    /// <remarks>
    /// Nor whether the levels of privacy count: only a user's own Windows can make what tells that they are not to, and Excel
    /// takes no other program's word for it (measured: it saves a file that says so with the levels switched on again).
    /// </remarks>
    static List<string> Said(byte[] file) => [.. MakeFacts.Read(file).Where(f => !f.StartsWith("noted ", StringComparison.Ordinal) && !f.StartsWith("queries CanEvaluate", StringComparison.Ordinal))];

    /// <summary>The file once the engine has refreshed it with one row more of every query; null where it loads none.</summary>
    static byte[]? Refreshed(byte[] file)
    {
        using var book = Workbook.Open(file);
        // Excel is a German one.
        book.Culture = Culture.DeDE;
        if (!book.Queries.Any(q => q.Tables.Count > 0))
            return null;
        foreach (var query in book.Queries.ToList())
            query.Formula = More(query.Formula);
        book.Refresh();
        book.Recalculate();
        return book.ToArray();
    }

    [SupportedOSPlatform("windows")]
    static byte[] Refreshed(ExcelSession excel, byte[] file, string folder)
    {
        var (path, saved) = (Path.Combine(folder, "Made.xlsx"), Path.Combine(folder, "Saved.xlsx"));
        File.WriteAllBytes(path, file);
        File.Delete(saved);
        dynamic book = excel.Open(path);
        try
        {
            // As wide as where the scripts are asked: columns are fitted to two thirds of the window at most.
            dynamic window = book.Windows[1];
            window.WindowState = -4143;
            window.Width = 1000;
            dynamic app = excel.Application;
            app.CalculateBeforeSave = true;
            foreach (dynamic query in book.Queries)
                query.Formula = More((string)query.Formula);
            book.RefreshAll();
            app.CalculateUntilAsyncQueriesDone();
            app.Calculate();
            book.SaveAs(Filename: saved, FileFormat: 51, AddToMru: false);
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return File.ReadAllBytes(saved);
    }

    /// <summary>The formula of a query with the last of its rows once more: #table(type table […],{{…},{…}}).</summary>
    static string More(string formula)
    {
        var (depth, quoted, from, last) = (0, false, -1, (From: -1, To: -1));
        for (var i = 0; i < formula.Length; i++)
        {
            if (formula[i] == '"')
                quoted = !quoted;
            else if (!quoted && formula[i] is ('(' or '[' or '{'))
            {
                if (++depth == 3 && formula[i] == '{')
                    from = i;
            }
            else if (!quoted && formula[i] is (')' or ']' or '}'))
            {
                if (depth-- == 3 && formula[i] == '}' && from >= 0)
                    last = (from, i + 1);
            }
        }
        return last.From < 0 || !formula.StartsWith("#table(type", StringComparison.Ordinal) ? formula : formula.Insert(last.To, "," + formula[last.From..last.To]);
    }
}
