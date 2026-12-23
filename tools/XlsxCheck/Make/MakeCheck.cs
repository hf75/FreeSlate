using System.Diagnostics;
using System.Text.RegularExpressions;
using XlsxCheck.Checks;

namespace XlsxCheck.Make;

/// <summary>
/// The engine's side of the scripts of `tests/corpus/xlsx/questions/make` (`XlsxCheck made`): each block is made through
/// the public interface, saved, and what the file says is held against what the file Excel made of the same lines says.
/// </summary>
public static partial class MakeCheck
{
    public static IEnumerable<string> Scripts(IReadOnlyList<string> filters)
    {
        var folder = Path.Combine(Repo.Corpus, "questions", "make");
        return Directory.EnumerateFiles(folder, "*.txt").Order(StringComparer.Ordinal)
            .Where(f => filters.Count == 0 || filters.Any(filter => Path.GetFileName(f).Contains(filter, StringComparison.OrdinalIgnoreCase)));
    }

    /// <param name="keep">A folder the workbooks made are kept in, to look at one.</param>
    public static int Run(List<string> filters, bool verbose, string? keep)
    {
        var clock = Stopwatch.StartNew();
        var results = new SortedDictionary<string, string>(StringComparer.Ordinal);
        var (same, different, unasked) = (0, 0, 0);
        foreach (var script in Scripts(filters))
        {
            var answers = MakeAnswers.Load(script);
            // Those no answer is held against are made only to be looked at.
            foreach (var block in MakeBlock.Read(script).Where(b => keep != null || !b.EngineOnly))
            {
                var name = $"{Path.GetFileNameWithoutExtension(script)}/{block.Name}";
                if (!answers.TryGetValue(block.Name, out var answer) || answer.Hash != block.Hash)
                {
                    answer = null;
                    if (!block.EngineOnly)
                    {
                        unasked++;
                        Console.WriteLine($"  {name}: Excel was not asked yet (XlsxCheck make {Path.GetFileNameWithoutExtension(script)})");
                    }
                    if (keep == null)
                        continue;
                }
                List<string> mine;
                try
                {
                    var (facts, file) = MakeEngine.Make(block);
                    mine = facts;
                    if (keep != null)
                        File.WriteAllBytes(Path.Combine(Directory.CreateDirectory(keep).FullName, name.Replace('/', ' ').Replace(':', ' ') + ".xlsx"), file);
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    mine = [$"failed: {e.GetType().Name}: {e.Message.Split('\n')[0]}"];
                    if (verbose)
                        Console.WriteLine(e);
                }
                if (answer == null)
                {
                    foreach (var refused in mine.Where(f => f.StartsWith("refused ", StringComparison.Ordinal) || f.StartsWith("failed", StringComparison.Ordinal)))
                        Console.WriteLine($"  {name}: {refused}");
                    continue;
                }
                // Answers from before the extensions of charts were looked at say nothing of them.
                if (!answer.Facts.Exists(f => f.StartsWith("kept ", StringComparison.Ordinal)))
                    mine.RemoveAll(f => f.StartsWith("kept ", StringComparison.Ordinal));
                results[name] = Compare(name, Compared(answer.Facts, block), Compared(mine, block), verbose);
                _ = results[name] == "ok" ? same++ : different++;
            }
        }
        Console.WriteLine($"made: {same} as Excel, {different} otherwise{(unasked > 0 ? $", {unasked} not asked yet" : "")}; {clock.Elapsed.TotalSeconds:F0} s");
        Baseline.Update("made", results);
        return 0;
    }

    /// <summary>Says what Excel's facts and the engine's differ in; "ok" for nothing.</summary>
    public static string Compare(string name, List<string> wanted, List<string> given, bool verbose)
    {
        var (missing, extra) = (Less(wanted, given), Less(given, wanted));
        if (missing.Count + extra.Count == 0)
            return "ok";
        var result = $"{missing.Count} missing, {extra.Count} more";
        Console.WriteLine($"{name}: {result}");
        foreach (var fact in missing.Take(verbose ? int.MaxValue : 6))
            Console.WriteLine($"    Excel   {fact}");
        foreach (var fact in extra.Take(verbose ? int.MaxValue : 6))
            Console.WriteLine($"    engine  {fact}");
        return result;
    }

    /// <summary>The facts both sides are compared by: without the first tab the narrow window of Excel's shows, and without a selection nobody made.</summary>
    public static List<string> Compared(List<string> facts, MakeBlock block)
    {
        var selects = block.Lines.Exists(l => l.Op is "select" or "freeze" or "unfreeze" || l.Op == "view" && (l.Has("split-row") || l.Has("split-column")));
        var changes = block.Lines.Exists(l => l.Op == "calculate");
        var list = new List<string>();
        foreach (var fact in facts)
        {
            if (fact.StartsWith("bookview firstSheet=", StringComparison.Ordinal))
                continue;
            var said = selects ? fact : Selection().Replace(fact, "");
            // Excel gives the hidden names of a model in a file it opened a number, and takes it away the next time.
            if (block.Given.Count > 0)
                said = ModelPlace().Replace(said, "$1");
            // What cube functions show Excel has not fetched yet when it saves a file it made (#N/A stands there); XlsxCheck cube holds the values.
            if (said.Contains("=CUBE", StringComparison.Ordinal))
                said = Fetched().Replace(said, "$1 ");
            // The members chosen of a field Excel lists in an order that is another one from run to run.
            if (said.Contains("FROM (SELECT ({", StringComparison.Ordinal))
                said = Chosen().Replace(said, m => $"FROM (SELECT ({{{string.Join(", ", m.Groups[1].Value.Split(", ").Order(StringComparer.Ordinal))}}})");
            // The text a chart of a newer kind keeps beside a cell stays the old one in an Excel without a window; the engine's says what the cell does.
            if (changes && said.StartsWith("newer", StringComparison.Ordinal))
                said = Beside().Replace(said, "$1");
            if (!said.EndsWith("<sheetView></sheetView>", StringComparison.Ordinal))
                list.Add(said);
        }
        return list;
    }

    /// <summary>What a list has more than another, each entry as often as it stands there.</summary>
    static List<string> Less(List<string> list, List<string> other)
    {
        var left = other.CountBy(f => f).ToDictionary(StringComparer.Ordinal);
        var rest = new List<string>();
        foreach (var fact in list)
        {
            if (left.GetValueOrDefault(fact) is > 0 and var count)
                left[fact] = count - 1;
            else
                rest.Add(fact);
        }
        return rest;
    }

    [GeneratedRegex("<selection[^>]*/>")]
    private static partial Regex Selection();

    [GeneratedRegex(@"(_xlcn\.WorksheetConnection_\w*[A-Za-z])1\b")]
    private static partial Regex ModelPlace();

    [GeneratedRegex(@"(=CUBE[^|]*?) -> [^|]*")]
    private static partial Regex Fetched();

    [GeneratedRegex(@"FROM \(SELECT \(\{([^{}]*)\}\)")]
    private static partial Regex Chosen();

    [GeneratedRegex("(<txData><f[^>]*>[^<]*</f>)(<v>[^<]*</v>|<v/>)")]
    private static partial Regex Beside();
}
