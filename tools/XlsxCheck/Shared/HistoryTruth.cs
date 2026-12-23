using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Shared;

/// <summary>
/// Asks Excel what the scripts in questions/history ask, those blocks that are new or changed since, and keeps its answers beside
/// them. With --engine it asks Excel the same of the workbooks the engine makes of the blocks, history and all: it has to open them
/// as they are, to list what is in them and to reject it as in its own.
/// </summary>
sealed class HistoryTruth : ICheckCommand
{
    public string Name => "history-truth";

    public string Help => "asks Excel what the scripts in questions/history ask; --redo all of them, --engine of the engine's workbooks (needs Excel)";

    public int Run(List<string> words, List<string> options)
    {
        if (!OperatingSystem.IsWindows())
            return 1;
        var folder = Path.Combine(Path.GetTempPath(), "freeslate-history-" + Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
        Directory.CreateDirectory(folder);
        try { return Ask(words, options, folder); }
        finally
        {
            try { Directory.Delete(folder, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> words, List<string> options, string folder)
    {
        var (engine, redo) = (options.Contains("--engine"), options.Contains("--redo"));
        var scripts = HistoryBlock.Scripts().Select(s => (Path: s, Blocks: HistoryBlock.Read(s), Answers: HistoryAnswers.Load(s))).ToList();
        var waiting = new Queue<(string Script, List<HistoryBlock> Blocks, Dictionary<string, HistoryAnswer> Answers, HistoryBlock Block)>();
        foreach (var (path, blocks, answers) in scripts)
        {
            foreach (var block in blocks.Where(b => words.Count == 0 || words.Any(w => $"{Path.GetFileNameWithoutExtension(path)}/{b.Name}".Contains(w, StringComparison.OrdinalIgnoreCase))))
            {
                if (engine || redo || !answers.TryGetValue(block.Name, out var known) || known.Hash != block.Hash)
                    waiting.Enqueue((path, blocks, answers, block));
            }
        }
        var (asked, failed, left, otherwise) = (0, 0, 0, engine ? Sharing(words, folder) : 0);
        while (waiting.Count > 0)
        {
            using var turn = new ExcelTurn();
            turn.WaitOne();
            var clock = Stopwatch.StartNew();
            using var excels = new Excels(folder);
            while (clock.Elapsed < TimeSpan.FromSeconds(120) && waiting.TryDequeue(out var next))
            {
                var name = $"{Path.GetFileNameWithoutExtension(next.Script)}/{next.Block.Name}";
                if (!engine && !excels.Lists && next.Block.Questions.Any(Lists))
                {
                    left++;
                    continue;
                }
                try
                {
                    if (engine)
                    {
                        var differences = OfEngine(excels, folder, next.Block, next.Answers[next.Block.Name], ref left);
                        otherwise += differences.Count;
                        foreach (var difference in differences)
                            Console.WriteLine($"  {name}: {difference}");
                    }
                    else
                    {
                        next.Answers[next.Block.Name] = Of(excels, folder, next.Block);
                        HistoryAnswers.Save(next.Script, next.Blocks, next.Answers, "Excel " + excels.Version);
                    }
                    asked++;
                }
                catch (Exception e) when (e is COMException or IOException or InvalidOperationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or ArgumentException or KeyNotFoundException)
                {
                    failed++;
                    Console.WriteLine($"  {name}: {e.Message}");
                    if (options.Contains("--verbose"))
                        Console.WriteLine(e);
                    excels.Clear();
                }
            }
        }
        Console.WriteLine($"history: {asked} blocks asked{(engine ? $" of the engine's workbooks, {otherwise} answers otherwise" : "")}, {failed} failed{(left > 0 ? $", {left} {(engine ? "questions" : "blocks")} left out: the default printer does not answer, which Excel needs to list changes" : "")}");
        return failed + otherwise == 0 ? 0 : 1;
    }

    static bool Lists(HistoryQuestion question) => question.Commands.Exists(c => c.Op == "list");

    /// <summary>Asks Excel about the workbooks of <see cref="SharingTruth"/>; how many answers are otherwise.</summary>
    [SupportedOSPlatform("windows")]
    static int Sharing(List<string> words, string folder)
    {
        var cases = SharingTruth.Cases.Where(c => words.Count == 0 || words.Any(w => ("sharing/" + c.Name).Contains(w, StringComparison.OrdinalIgnoreCase))).ToList();
        if (cases.Count == 0)
            return 0;
        var otherwise = 0;
        using var turn = new ExcelTurn();
        turn.WaitOne();
        using var excels = new Excels(folder);
        foreach (var (name, make, every, all) in cases)
        {
            var steps = every.Split("; ").Zip(all.Split("; ")).Where(s => s.First != "list" || excels.Lists).ToList();
            var (asked, wanted) = (string.Join("; ", steps.Select(s => s.First)), string.Join("; ", steps.Select(s => s.Second)));
            var file = make();
            string said;
            try { said = excels.Ask(e => SharingTruth.Ask(e, folder, file, asked)); }
            catch (Exception e) when (e is COMException or IOException or InvalidOperationException)
            {
                said = e.Message;
                excels.Clear();
            }
            if (said == wanted)
                continue;
            otherwise++;
            Console.WriteLine($"  sharing/{name}: {asked}\n      wanted  {wanted}\n      Excel   {said}");
        }
        Console.WriteLine($"sharing: {cases.Count} workbooks of the engine's asked about, {otherwise} otherwise");
        return otherwise;
    }

    [SupportedOSPlatform("windows")]
    static HistoryAnswer Of(Excels excels, string folder, HistoryBlock block)
    {
        var start = HistoryEngine.Base(block);
        var (file, facts) = excels.Ask(e => new HistoryExcel(e, folder).Make(block, start));
        return new HistoryAnswer(block.Hash, [.. facts, .. HistoryFacts.Saves(file, 1).SelectMany(s => s)], [.. block.Questions.Select(q => (q.Source, excels.Ask(e => new HistoryExcel(e, folder).Ask(block, q, file))))]);
    }

    [SupportedOSPlatform("windows")]
    static List<string> OfEngine(Excels excels, string folder, HistoryBlock block, HistoryAnswer answer, ref int left)
    {
        var differences = new List<string>();
        var start = HistoryEngine.Base(block);
        var (file, refused) = HistoryEngine.Make(block, start);
        // Where the script says that the engine says something else on purpose, Excel may say either of what the engine wrote: references it does
        // not find again with a log of its own it often finds with the engine's, which says of each where it stands.
        void Hold(string what, IReadOnlyList<string> wanted, IReadOnlyList<string> given, IReadOnlyList<string> otherwise, bool lost)
        {
            var open = otherwise.Select(o => o is ['-' or '+', ' ', ..] ? o[2..] : o.Split('\t')[0]).ToList();
            bool Sure(string fact) => !open.Exists(o => fact.StartsWith(o, StringComparison.Ordinal));
            if (HistoryAnswers.Difference([.. wanted.Where(Sure)], [.. given.Where(Sure)], [], lost) is { Length: > 0 } difference)
                differences.Add(what + difference.Replace("engine  ", "now     ", StringComparison.Ordinal));
        }
        // Most blocks begin with the same workbook.
        var base_ = (string.Join("\n", block.Before.Select(l => l.Source)), block.Formats);
        if (!Bases.TryGetValue(base_, out var before))
            Bases[base_] = before = excels.Ask(e => new HistoryExcel(e, folder).Cells(start, block.Formats));
        var after = excels.Ask(e => new HistoryExcel(e, folder).Cells(file, block.Formats));
        Hold("the workbook", answer.Facts, [.. refused, .. HistoryFacts.Changed(before, after), .. HistoryFacts.Saves(file, 1).SelectMany(s => s)], block.Otherwise, true);
        foreach (var (question, (_, said)) in block.Questions.Zip(answer.Answers))
        {
            if (!excels.Lists && Lists(question))
            {
                left++;
                continue;
            }
            Hold(question.Source, said, excels.Ask(e => new HistoryExcel(e, folder).Ask(block, question, file)), question.Otherwise, false);
        }
        return differences;
    }

    static readonly Dictionary<(string Lines, bool Formats), SortedDictionary<string, string>> Bases = [];
}
