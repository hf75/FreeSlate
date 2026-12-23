using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Checks;

namespace XlsxCheck.Binary;

/// <summary>
/// The check of writing .xlsb. "records" writes the workbooks Excel saved in both formats (questions/xlsb/books.txt,
/// from its .xlsx) and holds the records against those of Excel's .xlsb of the same session; "read" turns Excel's .xlsb
/// back into the parts of an .xlsx file and holds these against Excel's; "again" reads Excel's .xlsb, writes it once
/// more and holds the records against those it was read from, which leaves out all Excel does otherwise in its two files;
/// "back" writes every workbook the engine opens and reads it again, which has to give the same workbook; "excel" has
/// Excel open what the engine writes of the workbooks and holds what it makes of it against what it makes of themselves.
/// </summary>
public sealed class BinaryCommand : ICheckCommand
{
    public string Name => "xlsbwrite";
    public string Help => "[records|made|read|again|back|excel|sample|ask|speed|damage] [part of a name …] [--part=…] [--show=N] [--keep=folder]: writes workbooks as .xlsb; records: against the records of Excel's own .xlsb of the same workbooks; made: of those Excel made for it (ask); read: Excel's .xlsb against its .xlsx; again: Excel's .xlsb read and written against itself; back [--books=folder]: every workbook (of a folder) written and read again against itself (no Excel); excel [--saved] [--kept]: what Excel finds in the engine's .xlsb of a workbook against what it finds in the workbook (saved: in Excel's own of it; kept: only what Excel was asked before); sample: whether Excel finds the same in the engine's own workbooks, one with a password among them; speed [cells]: how long a large sheet takes; damage [--times=N] [--from=N]: files with damaged records are read without harm";

    public int Run(List<string> words, List<string> options)
    {
        string? Option(string name) => options.Find(o => o.StartsWith($"--{name}=", StringComparison.Ordinal))?[(name.Length + 3)..];
        var show = Option("show") is { } s ? int.Parse(s) : 2;
        var what = words.Count > 0 && words[0] is "records" or "made" or "read" or "again" or "back" or "excel" or "sample" or "ask" or "speed" or "damage" ? words[0] : "records";
        var filters = words.Where(w => w != what).ToList();
        List<string> only = Option("part") is { } parts ? [.. parts.Split(',')] : [];
        return what switch
        {
            "back" => BackCheck.Run(filters, show, only, Option("keep"), Option("books")),
            "damage" when OperatingSystem.IsWindows() => DamageCheck.Run(Both(projects: true).Where(b => filters.Count == 0 || filters.Exists(f => b.Name.Contains(f, StringComparison.OrdinalIgnoreCase))).Select(b => (b.Name, b.Binary)),
                Option("times") is { } times ? int.Parse(times) : 20, Option("from") is { } start ? int.Parse(start) : 0, show),
            "speed" => SpeedCheck.Run(filters.Count > 0 ? int.Parse(filters[0]) : 1_000_000),
            "excel" when OperatingSystem.IsWindows() => FeatureBooks.Own(!options.Contains("--kept")) + OpenCheck.Run(Sources(options.Contains("--saved")), filters, show, only, ask: !options.Contains("--kept"), options.Contains("--saved") ? "saved" : "ours"),
            "sample" when OperatingSystem.IsWindows() => OpenCheck.Sample(show),
            "ask" when OperatingSystem.IsWindows() => FeatureBooks.Run(filters),
            "read" when OperatingSystem.IsWindows() => ReadBinary.Run(Both(filters.Exists(f => f.StartsWith("projects", StringComparison.Ordinal))), filters, show, only, Option("keep")),
            "again" when OperatingSystem.IsWindows() => Records([.. Both(projects: true).Select(b => (b.Name, b.Binary, b.Binary))], filters, show, only, Option("keep")),
            "made" when OperatingSystem.IsWindows() => Records([.. FeatureBooks.Made().Select(n => Pair(n, FeatureBooks.Folder(n)))], filters, show, only, Option("keep")),
            _ => Records([.. XlsbBooks.Chosen().Select(n => Pair(n, XlsbBooks.Folder("corpus/" + n)))], filters, show, only, Option("keep")),
        };
    }

    static (string Name, string Source, string Excel) Pair(string name, string folder) => (name, Path.Combine(folder, "excel.xlsx"), Path.Combine(folder, "excel.xlsb"));

    /// <summary>
    /// The workbooks Excel saved in both formats: the chosen ones and those it made for the check; the .xlsb files of the
    /// projects only where they are asked for, as Excel numbers fonts and formats anew where it saves these again.
    /// </summary>
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    static List<(string Name, string Binary, string Truth)> Both(bool projects)
    {
        var books = new List<(string, string, string)>();
        foreach (var name in XlsbBooks.Chosen())
            books.Add((name, Path.Combine(XlsbBooks.Folder("corpus/" + name), "excel.xlsb"), Path.Combine(XlsbBooks.Folder("corpus/" + name), "excel.xlsx")));
        foreach (var name in FeatureBooks.Made())
            books.Add(("made/" + name, Path.Combine(FeatureBooks.Folder(name), "excel.xlsb"), Path.Combine(FeatureBooks.Folder(name), "excel.xlsx")));
        foreach (var name in projects ? XlsbBooks.Projects() : [])
            books.Add(("projects/" + name, XlsbBooks.ProjectFile(name), Path.Combine(XlsbBooks.Folder("projects/" + name), "excel.xlsx")));
        return books;
    }

    /// <summary>The workbooks Excel is to open as the engine writes them: the chosen ones as they are, or as Excel saved them, and those Excel made; what Excel saved of each.</summary>
    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    static List<(string Name, string Source, string Truth)> Sources(bool saved)
    {
        var books = new List<(string, string, string)>();
        foreach (var name in XlsbBooks.Chosen())
        {
            var truth = Path.Combine(XlsbBooks.Folder("corpus/" + name), "excel.xlsx");
            books.Add((name, saved ? truth : Repo.File(name), truth));
        }
        foreach (var name in FeatureBooks.Made().Where(n => n != "macros"))
            books.Add(("made/" + name, Path.Combine(FeatureBooks.Folder(name), "excel.xlsx"), Path.Combine(FeatureBooks.Folder(name), "own.xlsx")));
        return books;
    }

    static int Records(List<(string Name, string Source, string Excel)> chosen, List<string> filters, int show, List<string> parts, string? keep)
    {
        var compare = new RecordCompare(show, parts);
        var (books, failed) = (0, 0);
        var time = Stopwatch.StartNew();
        var others = new Dictionary<string, (int Count, string First)>(StringComparer.Ordinal);
        foreach (var (name, source, excel) in chosen.Where(n => filters.Count == 0 || filters.Any(f => n.Name.Contains(f, StringComparison.OrdinalIgnoreCase))))
        {
            if (!File.Exists(source) || !File.Exists(excel))
                continue;
            books++;
            byte[] written;
            try
            {
                using var book = Repo.Opened(File.ReadAllBytes(source), source == excel ? WorkbookFormat.Binary : WorkbookFormat.OpenXml);
                written = book.ToArray(WorkbookFormat.Binary);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                failed++;
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}\n{(show > 2 ? e.StackTrace : e.StackTrace?.Split('\n').FirstOrDefault())}");
                continue;
            }
            if (keep != null)
            {
                var path = Path.Combine(keep, name.Replace('/', '_') + ".xlsb");
                Directory.CreateDirectory(keep);
                File.WriteAllBytes(path, written);
            }
            foreach (var line in compare.Compare(name, File.ReadAllBytes(excel), written))
            {
                var (count, first) = others.GetValueOrDefault(line, (0, name));
                others[line] = (count + 1, first);
            }
        }
        Console.WriteLine("parts:");
        foreach (var (line, (count, first)) in others.OrderByDescending(o => o.Value.Count))
            Console.WriteLine($"  {count,4} {line} ({first})");
        Console.WriteLine("records (the same, differing, missing, more):");
        foreach (var (key, counts) in compare.Counts.Where(c => c.Value[1] + c.Value[2] + c.Value[3] > 0))
            Console.WriteLine($"  {key}: {string.Join(' ', counts)}");
        Console.WriteLine("differences:");
        foreach (var (what, (count, examples)) in compare.Differences.OrderByDescending(d => d.Value.Count))
        {
            Console.WriteLine($"  {count,6} {what}");
            foreach (var example in examples)
                Console.WriteLine($"        {example}");
        }
        long Sum(int column) => compare.Counts.Sum(c => (long)c.Value[column]);
        Console.WriteLine($"xlsbwrite records: {books} workbooks, {failed} not written; records {Sum(0)} the same, {Sum(1)} differ, {Sum(2)} missing, {Sum(3)} more; {time.Elapsed.TotalSeconds:0} s");
        return failed == 0 ? 0 : 1;
    }
}
