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
    /// connections, names and the list of its tables made anew too, and without the last row of each table; less/star is the workbook without the
    /// second table of its model, last/star with the last only, more/star with more of all kinds in it; kept/star is Excel's own workbook, to see
    /// what comes of that (only when asked for).
    /// </param>
    /// <param name="Facts">What the model says as it is written.</param>
    /// <param name="Refreshed">The model as it is to be when Excel has asked for its rows again.</param>
    sealed record Written(string Name, string File, string Saved, DataModel Model, List<string> Facts, DataModel Refreshed, List<string> RefreshedFacts);

    public static int Run(List<string> names, bool verbose)
    {
        var folder = Path.Combine(ModelScript.Artifacts, "written");
        Directory.CreateDirectory(folder);
        var scripts = ModelScript.All([]).Where(s => File.Exists(s.Workbook)).Select(s => s.Name).ToList();
        var all = ModelMade.Names.Select(n => "made/" + n).Concat(scripts.Select(n => "again/" + n)).Concat(scripts.Select(n => "anew/" + n))
            .Concat(scripts.Where(n => n is "star" or "queries").SelectMany(n => (string[])["less/" + n, "last/" + n, "more/" + n]))
            .Where(n => names.Count == 0 ? !n.EndsWith("/million", StringComparison.Ordinal) : names.Contains(n) || names.Contains(n[..n.IndexOf('/')]))
            .Concat(names.Where(n => n.StartsWith("kept/", StringComparison.Ordinal))).ToList();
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
        DataModel? refreshed = null;
        if (name.StartsWith("made/", StringComparison.Ordinal))
        {
            using var made = ModelMade.Of(name[(name.IndexOf('/') + 1)..]);
            made.Book.Save(file);
            model = made.Model;
        }
        else if (name[..5] == "kept/")
        {
            File.Copy(ModelScript.All([name[5..]])[0].Workbook, file, true);
            using var book = Workbook.Open(file);
            model = book.ReadModel()!;
        }
        else if (name[..5] == "more/")
        {
            using var made = ModelMade.More(name[5..], Workbook.Open(ModelScript.All([name[5..]])[0].Workbook));
            made.Book.Save(file);
            model = made.Model;
        }
        else if (name[..5] is "less/" or "last/")
        {
            using var book = Workbook.Open(ModelScript.All([name[5..]])[0].Workbook);
            model = book.ReadModel()!;
            foreach (var table in name[..5] == "less/" ? [model.Tables[1]] : model.Tables.SkipLast(1).ToList())
            {
                foreach (var measure in model.Measures.Where(m => m.Formula.Contains(table.Name, StringComparison.OrdinalIgnoreCase)).ToList())
                    measure.Table.Remove(measure);
                model.Remove(table);
            }
            book.WriteModel(model);
            book.Save(file);
        }
        else
        {
            using var book = Workbook.Open(ModelScript.All([name[(name.IndexOf('/') + 1)..]])[0].Workbook);
            var whole = book.ReadModel()!;
            var anew = name.StartsWith("anew/", StringComparison.Ordinal);
            model = ModelMade.Copy(whole, anew);
            if (anew)
            {
                refreshed = whole;
                book.WriteModel(null);
                foreach (var table in model.Tables)
                    table.Connection = null;
            }
            book.WriteModel(model);
            book.Save(file);
        }
        refreshed = Refreshed(refreshed ?? model);
        return new Written(name, file, saved, model, Facts(model), refreshed, Facts(refreshed));

        static List<string> Facts(DataModel of) => [.. ModelFacts.Of(ModelMade.SeenByExcel(of)), .. ModelUses.Of(of)];
    }

    /// <summary>
    /// What a refresh makes of a model, measured on Excel's own workbooks: a table of a sheet has a row even where nothing is in it, and an amount of
    /// money becomes a decimal number, which is what a sheet and a query give.
    /// </summary>
    static DataModel Refreshed(DataModel model)
    {
        var refreshed = ModelMade.Copy(model);
        foreach (var table in refreshed.Tables.Where(t => t.SourceKind != ModelSourceKind.None && t.Formula == null).ToList())
        {
            var isEmpty = table is { Rows: 0, SourceKind: ModelSourceKind.Worksheet };
            foreach (var column in table.Columns.Where(c => c.Formula == null).ToList())
            {
                if (isEmpty)
                    column.Data = ModelData.From(column.Type, [ModelValue.Blank]);
                else if (column.Type == ModelType.Currency)
                    column.Data = ModelData.From(ModelType.DecimalNumber, Enumerable.Range(0, table.Rows).Select(row => column.Data[row] is { IsBlank: false } money ? ModelValue.Of(money.Whole / 10000.0) : ModelValue.Blank));
            }
        }
        return refreshed;
    }

    /// <summary>What can be compared after a refresh: the table of the workbook "invoices" counts the days until today.</summary>
    static List<string> OfToday(string name, List<string> facts) =>
        name.EndsWith("/invoices", StringComparison.Ordinal) ? facts.FindAll(f => !f.StartsWith("values ", StringComparison.Ordinal) && !f.StartsWith("row ", StringComparison.Ordinal) && !f.StartsWith("order ", StringComparison.Ordinal)) : facts;

    /// <param name="spoiled">Whether Excel refused the model: it then refuses all others until it starts again.</param>
    static string Ask(ExcelSession excel, Written written, bool verbose, out bool spoiled)
    {
        spoiled = false;
        var asked = new ModelExcel(excel);
        var step = "opened";
        try
        {
            File.Delete(written.Saved);
            var (opened, changed) = asked.Use(written.File, written.Saved, written.Model, written.Refreshed, what => step = what);
            var result = ModelCommand.Compare(written.Name + " opened", opened, written.Facts, verbose);
            if (result != "ok")
                return "opened: " + result;
            var table = written.Model.Tables[0].Name;
            List<string> wanted = [.. written.RefreshedFacts, ModelFacts.Measure(table, ModelExcel.Added, "#,0", false, "", ModelExcel.Count(table))];
            result = ModelCommand.Compare(written.Name + " changed", OfToday(written.Name, changed), OfToday(written.Name, wanted), verbose);
            if (result != "ok")
                return "changed and refreshed: " + result;
            using var book = Workbook.Open(written.Saved);
            var again = book.ReadModel()!;
            result = ModelCommand.Compare(written.Name + " saved", changed, [.. ModelFacts.Of(ModelMade.SeenByExcel(again)), .. ModelUses.Of(again)], verbose);
            return result == "ok" ? "ok" : "saved by Excel: " + result;
        }
        catch (Exception e) when (ModelExcel.IsFailure(e) || e is InvalidDataException)
        {
            spoiled = true;
            return $"not {step}: {ModelExcel.Reason(e)}";
        }
    }
}
