using System.Diagnostics;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Excel;

namespace XlsxCheck.Model;

/// <summary>
/// Models the engine wrote, in Excel's hands: it opens the workbook, tells what is in the model, answers by its indexes, takes a measure, refreshes
/// the model and saves it; and what it saved is read again.
/// </summary>
[SupportedOSPlatform("windows")]
static class ModelWritten
{
    /// <summary>How long Excel is kept from others at a time.</summary>
    static readonly TimeSpan Longest = TimeSpan.FromSeconds(150);

    /// <param name="Name">
    /// made/star is one the engine made, again/star the workbook of the script star with its model written anew, anew/star the same with its
    /// connections, names and the list of its tables made anew too, and without the last row of each table.
    /// </param>
    /// <param name="Facts">What the model says as it is written.</param>
    /// <param name="Refreshed">What it is to say when Excel has asked for its rows again.</param>
    sealed record Written(string Name, string File, string Saved, DataModel Model, List<string> Facts, List<string> Refreshed);

    public static int Run(List<string> names, bool verbose)
    {
        var folder = Path.Combine(ModelScript.Artifacts, "written");
        Directory.CreateDirectory(folder);
        var scripts = ModelScript.All([]).Where(s => File.Exists(s.Workbook)).Select(s => s.Name).ToList();
        var all = ModelMade.Names.Select(n => "made/" + n).Concat(scripts.Select(n => "again/" + n)).Concat(scripts.Select(n => "anew/" + n))
            .Where(n => names.Count == 0 ? !n.EndsWith("/million", StringComparison.Ordinal) : names.Contains(n) || names.Contains(n[..n.IndexOf('/')])).ToList();
        var results = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var waiting = new Queue<Written>();
        foreach (var name in all)
        {
            var clock = Stopwatch.StartNew();
            try
            {
                waiting.Enqueue(Write(name, folder));
                if (verbose)
                    Console.WriteLine($"  {name}: written in {clock.ElapsedMilliseconds} ms");
            }
            catch (Exception e) when (e is InvalidOperationException or IOException or InvalidDataException or ArgumentException or FormatException)
            {
                results[name] = "not written: " + e.Message;
            }
        }
        while (waiting.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            var clock = Stopwatch.StartNew();
            try
            {
                using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(170) };
                do
                {
                    var written = waiting.Dequeue();
                    var began = clock.Elapsed;
                    results[written.Name] = Ask(excel, written, verbose, out var spoiled);
                    Console.WriteLine($"  {written.Name}: {results[written.Name]} ({(clock.Elapsed - began).TotalSeconds:F0} s)");
                    if (excel.Broken || spoiled)
                        break;
                }
                while (waiting.Count > 0 && clock.Elapsed < Longest);
            }
            finally
            {
                turn.Release();
            }
        }
        Console.WriteLine($"model write: {results.Values.Count(r => r == "ok")} of {results.Count} as they should be");
        return results.Values.Count(r => r != "ok");
    }

    static Written Write(string name, string folder)
    {
        var file = Path.Combine(folder, name.Replace('/', '-') + ".xlsx");
        var saved = Path.Combine(folder, name.Replace('/', '-') + "-saved.xlsx");
        DataModel model;
        List<string>? refreshed = null;
        if (name.StartsWith("made/", StringComparison.Ordinal))
        {
            using var made = ModelMade.Of(name[(name.IndexOf('/') + 1)..]);
            made.Book.Save(file);
            model = made.Model;
        }
        else
        {
            using var book = Workbook.Open(ModelScript.All([name[(name.IndexOf('/') + 1)..]])[0].Workbook);
            var whole = book.ReadModel()!;
            var anew = name.StartsWith("anew/", StringComparison.Ordinal);
            model = ModelMade.Copy(whole, anew);
            if (anew)
            {
                refreshed = Facts(whole);
                book.WriteModel(null);
                foreach (var table in model.Tables)
                    table.Connection = null;
            }
            book.WriteModel(model);
            book.Save(file);
        }
        var facts = Facts(model);
        return new Written(name, file, saved, model, facts, refreshed ?? facts);

        static List<string> Facts(DataModel model) => [.. ModelFacts.Of(model), .. ModelUses.Of(model)];
    }

    /// <param name="spoiled">Whether Excel refused the model: it then refuses all others until it starts again.</param>
    static string Ask(ExcelSession excel, Written written, bool verbose, out bool spoiled)
    {
        spoiled = false;
        var asked = new ModelExcel(excel);
        var step = "opened";
        try
        {
            File.Delete(written.Saved);
            var (opened, changed) = asked.Use(written.File, written.Saved, written.Model, what => step = what);
            var result = ModelCommand.Compare(written.Name + " opened", opened, written.Facts, verbose);
            if (result != "ok")
                return "opened: " + result;
            var table = written.Model.Tables[0].Name;
            result = ModelCommand.Compare(written.Name + " changed", changed, [.. written.Refreshed, ModelFacts.Measure(table, ModelExcel.Added, "#,0", false, "", ModelExcel.Count(table))], verbose);
            if (result != "ok")
                return "changed and refreshed: " + result;
            using var book = Workbook.Open(written.Saved);
            var again = book.ReadModel()!;
            result = ModelCommand.Compare(written.Name + " saved", changed, [.. ModelFacts.Of(again), .. ModelUses.Of(again)], verbose);
            return result == "ok" ? "ok" : "saved by Excel: " + result;
        }
        catch (Exception e) when (ModelExcel.IsFailure(e) || e is InvalidDataException)
        {
            spoiled = true;
            return $"not {step}: {ModelExcel.Reason(e)}";
        }
    }
}
