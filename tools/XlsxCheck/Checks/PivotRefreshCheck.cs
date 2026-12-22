using System.Text.Json;
using System.Text.Json.Nodes;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

// XlsxCheck pivot refresh: the corpus's caches read anew from their sources, and held against what Excel's refresh
// made of them. XlsxCheck pivot getpivotdata: the questions of the scripts, asked of the tables Excel made.
public static partial class PivotCheck
{
    static int Refresh(List<string> filters, bool verbose)
    {
        Console.WriteLine("pivot refresh: the engine refreshes the caches Excel refreshed");
        var corpus = new Tally();
        var (definitions, caches, refused) = (0, 0, 0);
        void Hold(string name, byte[] file, byte[] excel, PivotFacts facts, bool hashTexts, Tally tally)
        {
            byte[] engine;
            try
            {
                using var book = Workbook.Open(file, Repo.Password(name));
                book.Culture = Culture.DeDE;
                foreach (var cache in book.PivotCaches)
                    cache.Refresh();
                engine = book.ToArray();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                tally.Books++;
                tally.Tables += facts.Tables.Count;
                tally.Failed += facts.Tables.Count;
                refused += e is InvalidOperationException ? 1 : 0;
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}");
                if (verbose)
                    Console.WriteLine(e.StackTrace);
                return;
            }
            PivotCheck.Hold(name, engine, PivotFacts.Read(engine, hashTexts), excel, facts, tally, verbose);
            var (mine, theirs) = (Markups(engine), Markups(excel));
            foreach (var (table, markup) in theirs)
            {
                if (!mine.TryGetValue(table, out var have))
                    continue;
                definitions += Lines(name, table + " definition", have.Table, markup.Table, verbose) ? 1 : 0;
                caches += Lines(name, table + " cache", have.Cache, markup.Cache, verbose) ? 1 : 0;
            }
        }
        var folder = Path.Combine(Repo.Corpus, "questions", "pivot", "corpus");
        foreach (var answer in Directory.GetFiles(folder, "*.json").Order(StringComparer.Ordinal))
        {
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            var name = (string)node["name"]!;
            if (node["facts"] is not { } facts || !Chosen(filters, name) || node["errors"] is JsonArray { Count: > 0 })
                continue;
            var refreshed = Path.Combine(Repo.Artifacts, "pivot", "refreshed", name.Replace('/', Path.DirectorySeparatorChar));
            if (File.Exists(refreshed))
                Hold(name, File.ReadAllBytes(Repo.File(name)), File.ReadAllBytes(refreshed), facts.Deserialize<PivotFacts>(PivotFacts.Json)!, true, corpus);
        }
        corpus.Print("corpus");
        Console.WriteLine($"    {definitions} definitions and {caches} caches with Excel's markup, {refused} refused");
        // Excel's own tables refreshed once more stay as they are.
        (definitions, caches, refused) = (0, 0, 0);
        var own = new Tally();
        foreach (var script in PivotScript.All(filters))
        {
            var answer = Path.ChangeExtension(script.Path, ".json");
            var made = Path.Combine(Repo.Artifacts, "pivot", "own", script.Name + ".xlsx");
            if (!File.Exists(answer) || !File.Exists(made))
                continue;
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            if (node["facts"] is not { } facts || node["error"] != null)
                continue;
            var file = File.ReadAllBytes(made);
            Hold(script.Name, file, file, facts.Deserialize<PivotFacts>(PivotFacts.Json)!, false, own);
        }
        own.Print("own");
        Console.WriteLine($"    {definitions} definitions and {caches} caches with Excel's markup, {refused} refused");
        return corpus.Failed + own.Failed;
    }

    static int GetPivotData(List<string> filters)
    {
        Console.WriteLine("pivot getpivotdata: the questions of the scripts asked of Excel's tables");
        var (asked, same) = (0, 0);
        foreach (var script in PivotScript.All(filters))
        {
            var answer = Path.ChangeExtension(script.Path, ".json");
            var made = Path.Combine(Repo.Artifacts, "pivot", "own", script.Name + ".xlsx");
            if (!File.Exists(answer) || !File.Exists(made) || JsonNode.Parse(File.ReadAllText(answer))!["facts"]?.Deserialize<PivotFacts>(PivotFacts.Json) is not { Answers: { } excel })
                continue;
            using var book = Workbook.Open(File.ReadAllBytes(made));
            book.Culture = Culture.DeDE;
            // Without the values Excel gave them, which a formula that cannot be calculated would keep.
            var sheet = book.Sheet(PivotFacts.Questions)!;
            for (var r = 0; r < excel.Count; r++)
            {
                var formula = sheet.Formula(r, 0)!;
                sheet.SetValue(r, 0, "?");
                sheet.SetFormula(r, 0, formula);
            }
            book.Calculate();
            var (a, s) = Answers(script, PivotFacts.Read(book.ToArray(), hashTexts: false), excel);
            (asked, same) = (asked + a, same + s);
        }
        Console.WriteLine($"  {asked} questions, {same} the same");
        return asked - same;
    }

    /// <summary>Holds the answers of a script's questions against Excel's.</summary>
    static (int Asked, int Same) Answers(PivotScript script, PivotFacts engine, List<string> excel)
    {
        var questions = script.Steps.Where(s => s.Verb == "ask").ToList();
        var same = 0;
        for (var i = 0; i < excel.Count; i++)
        {
            var have = engine.Answers is { } mine && i < mine.Count ? mine[i] : "-";
            if (have == excel[i] || Close(have, excel[i]))
                same++;
            else
                Console.WriteLine($"  {script.Name} {(i < questions.Count ? questions[i].Arg(0) : "")}: {have} / {excel[i]}");
        }
        return (excel.Count, same);
    }
}
