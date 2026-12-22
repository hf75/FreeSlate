namespace XlsxCheck.Checks;

/// <summary>
/// A check's results, one line per workbook, kept in artifacts/xlsx/runs/&lt;check&gt;.tsv: the lean regression baseline.
/// A run over all workbooks compares its lines with those of the run before and names the workbooks whose line changed.
/// </summary>
public static class Baseline
{
    static string PathOf(string check) => Path.Combine(Repo.Runs, check + ".tsv");

    public static Dictionary<string, string> Load(string check)
    {
        var lines = new Dictionary<string, string>(StringComparer.Ordinal);
        if (!File.Exists(PathOf(check)))
            return lines;
        foreach (var line in File.ReadLines(PathOf(check)))
        {
            var tab = line.IndexOf('\t');
            if (tab > 0)
                lines[line[..tab]] = line[(tab + 1)..];
        }
        return lines;
    }

    /// <summary>
    /// Merges a run's lines into the kept ones and prints what changed: better, worse (by the leading word of the line,
    /// "ok" being the best) and other changes.
    /// </summary>
    public static void Update(string check, IReadOnlyDictionary<string, string> results, bool quiet = false)
    {
        var kept = Load(check);
        var (better, worse, other) = (new List<string>(), new List<string>(), new List<string>());
        foreach (var (name, result) in results)
        {
            var line = result.ReplaceLineEndings(" ");
            if (kept.TryGetValue(name, out var before) && before != line)
            {
                var (was, now) = (before.StartsWith("ok", StringComparison.Ordinal), line.StartsWith("ok", StringComparison.Ordinal));
                (was == now ? other : now ? better : worse).Add($"{name}: {before}  ->  {line}");
            }
            kept[name] = line;
        }
        Directory.CreateDirectory(Path.GetDirectoryName(PathOf(check))!);
        File.WriteAllLines(PathOf(check), kept.OrderBy(k => k.Key, StringComparer.Ordinal).Select(k => $"{k.Key}\t{k.Value}"));
        if (quiet)
            return;
        Console.WriteLine($"since the run before: {better.Count} better, {worse.Count} worse, {other.Count} changed otherwise");
        foreach (var line in worse.Take(40))
            Console.WriteLine($"  WORSE  {line}");
        foreach (var line in other.Take(10))
            Console.WriteLine($"  other  {line}");
    }
}
