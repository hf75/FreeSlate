using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Xls;

/// <summary>
/// The checks of writing .xls. Without Excel: `xlswrite roundtrip` writes every workbook the engine opens as .xls, reads
/// it again and compares; with it: `xlswrite excel folder` has Excel save the workbooks of a folder in the other format.
/// </summary>
sealed class XlsWriteCommand : ICheckCommand
{
    public string Name => "xlswrite";

    public string Help => "xlswrite roundtrip [names]: every workbook written as .xls and read again; records [names]: our .xls of the chosen workbooks against Excel's, one kind of record after the other; "
        + "issues [names]: what the workbooks would lose, as CompatibilityIssues tells it; ask [names]: Excel opens our .xls and saves it as .xlsx; asked [names]: that against the .xlsx Excel made of its own .xls; "
        + "convert in out.xls: writes one; read in.xls folder: the package read of one; excel folder: Excel saves the .xlsx of a folder as .xls and the .xls as .xlsx, into its subfolder excel";

    public int Run(List<string> words, List<string> options)
    {
        switch (words.FirstOrDefault())
        {
            case "records":
                return Records(words.Skip(1).ToList(), options);
            case "roundtrip":
                return RoundTrip(words.Skip(1).ToList(), options);
            case "issues":
                return Issues(words.Skip(1).ToList(), options);
            case "convert" when words.Count > 2:
                // One workbook, or those of a folder.
                foreach (var from in Directory.Exists(words[1]) ? Directory.GetFiles(words[1]).Where(f => Path.GetExtension(f) is ".xlsx" or ".xlsm").ToArray() : [words[1]])
                {
                    try
                    {
                        using var book = Workbook.Open(from);
                        book.Culture = Spoken(options);
                        book.Save(Directory.Exists(words[1]) ? Path.Combine(words[2], Path.GetFileNameWithoutExtension(from) + ".xls") : words[2], Password(options));
                    }
                    catch (Exception e) when (e is not OutOfMemoryException && Directory.Exists(words[1]))
                    {
                        Console.WriteLine($"  {Path.GetFileName(from)}: {e.GetType().Name}: {e.Message}");
                    }
                }
                return 0;
            case "read" when words.Count > 2:
                // The package the reader makes of a workbook or of those of a folder.
                Directory.CreateDirectory(words[2]);
                foreach (var from in Directory.Exists(words[1]) ? Directory.GetFiles(words[1], "*.xls", SearchOption.AllDirectories) : [words[1]])
                {
                    var password = Password(options);
                    try
                    {
                        var to = Path.Combine(words[2], (Directory.Exists(words[1]) ? Path.GetRelativePath(words[1], from) : Path.GetFileName(from)) + ".xlsx");
                        Directory.CreateDirectory(Path.GetDirectoryName(to)!);
                        File.WriteAllBytes(to, FreeSlate.Xlsx.Xls.XlsxParts.Write(FreeSlate.Xlsx.Xls.XlsFile.Read(File.ReadAllBytes(from), password)));
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        Console.WriteLine($"  {Path.GetFileName(from)}: {e.GetType().Name}: {e.Message}");
                    }
                }
                return 0;
            case "excel" when words.Count > 1 && OperatingSystem.IsWindows():
                return Excel(words[1], options);
            case "ask" when OperatingSystem.IsWindows():
                return Ask(words.Skip(1).ToList(), options);
            case "asked":
                return Asked(words.Skip(1).ToList(), options);
            default:
                Console.Error.WriteLine(Help);
                return 2;
        }
    }

    /// <summary>
    /// The language the files are written for (`--culture=en-US`). The Excel that answers here is a German one, which finds
    /// the functions of the former add-in in .xls files only by their German names.
    /// </summary>
    static Culture Spoken(List<string> options) =>
        Culture.Get(options.Where(o => o.StartsWith("--culture=", StringComparison.Ordinal)).Select(o => o[10..]).FirstOrDefault("de-DE"));

    /// <summary>What saving the workbooks as .xls would lose. `--kind=Problem` lists the workbooks with one, `--most=N` how many.</summary>
    static int Issues(List<string> filters, List<string> options)
    {
        var only = options.Where(o => o.StartsWith("--kind=", StringComparison.Ordinal)).Select(o => o[7..]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..])).FirstOrDefault(only.Count > 0 ? 200 : 3);
        var found = new SortedDictionary<string, (int Books, long Items, List<string> Notes)>(StringComparer.Ordinal);
        var (done, free, failed) = (0, 0, 0);
        Parallel.ForEach(Repo.Workbooks().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))), new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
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
                    var issues = book.CompatibilityIssues();
                    lock (found)
                    {
                        done++;
                        free += issues.Any(i => i.Loss == CompatibilityLoss.Content) ? 0 : 1;
                        foreach (var kind in issues.GroupBy(i => $"{i.Loss} {i.Problem}"))
                        {
                            var entry = found.GetValueOrDefault(kind.Key, (0, 0, []));
                            if (only.Count == 0 || only.Contains(kind.First().Problem.ToString()))
                                entry.Item3.AddRange(kind.Take(only.Count == 0 ? 1 : 5).Select(i => $"{name}: {i}"));
                            found[kind.Key] = (entry.Item1 + 1, entry.Item2 + kind.Sum(i => (long)i.Count), entry.Item3);
                        }
                    }
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    lock (found)
                    {
                        failed++;
                        Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message} {string.Join(" | ", (e.StackTrace ?? "").Split('\n').Take(2).Select(l => l.Trim()))}");
                    }
                }
            }
        });
        foreach (var key in found.Keys.Where(k => only.Count > 0 && !only.Contains(k[(k.IndexOf(' ') + 1)..])).ToList())
            found.Remove(key);
        Report(found, [], most);
        Console.WriteLine($"xlswrite issues: {done} workbooks, {free} without a loss of content, {failed} failed");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// Writes the workbooks as .xls, reads each again and holds it against what was written: what differs is what the
    /// format cannot hold, or a mistake. `--kind=category` shows what differs in one respect, `--most=N` how many of each.
    /// </summary>
    static int RoundTrip(List<string> filters, List<string> options)
    {
        var only = options.Where(o => o.StartsWith("--kind=", StringComparison.Ordinal)).Select(o => o[7..]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..])).FirstOrDefault(only.Count > 0 ? 100 : 3);
        var names = Repo.Workbooks().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).ToList();
        var categories = new SortedDictionary<string, (int Books, long Items, List<string> Notes)>(StringComparer.Ordinal);
        var (failed, done, unopened, alike) = (0, 0, 0, 0);
        long cells = 0, same = 0;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
        {
            Workbook book;
            try
            {
                book = Workbook.Open(Repo.File(name), Repo.Password(name));
                foreach (var sheet in book.Sheets)
                    sheet.Load();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                Interlocked.Increment(ref unopened);
                return;
            }
            using (book)
            {
                try
                {
                    var started = clock.Elapsed;
                    using var again = Repo.Opened(book.ToArray(WorkbookFormat.Excel97), WorkbookFormat.Excel97);
                    foreach (var sheet in again.Sheets)
                        sheet.Load();
                    var (all, equal, differences, notes) = XlsCheck.Held(again, book);
                    lock (categories)
                    {
                        done++;
                        (cells, same) = (cells + all, same + equal);
                        if (differences.Count == 0)
                            alike++;
                        if (clock.Elapsed - started > TimeSpan.FromSeconds(20))
                            Console.WriteLine($"  {name}: took {(clock.Elapsed - started).TotalSeconds:F0} s");
                        foreach (var (category, count) in differences)
                        {
                            if (!categories.TryGetValue(category, out var entry))
                                entry = (0, 0, []);
                            var few = notes.Where(n => n.StartsWith("[" + category + "]", StringComparison.Ordinal)).Take(only.Count > 0 ? 12 : 1).Select(n => $"{name}: {n[(category.Length + 3)..]}").ToList();
                            entry.Notes.AddRange(few);
                            categories[category] = (entry.Books + 1, entry.Items + count, entry.Notes);
                        }
                    }
                }
                catch (Exception e) when (e is not OutOfMemoryException)
                {
                    lock (categories)
                    {
                        failed++;
                        Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message} {string.Join(" | ", (e.StackTrace ?? "").Split('\n').Take(2).Select(l => l.Trim()))}");
                    }
                }
            }
        });
        Report(categories, only, most);
        Console.WriteLine($"xlswrite roundtrip: {done} workbooks written and read, {alike} alike in every respect, {failed} failed, {unopened} not opened; {cells:N0} cells, {same:N0} the same; {clock.Elapsed.TotalSeconds:F0} s");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// Writes the chosen workbooks as .xls and holds their records against those of the files Excel saved. `--kind=Name`
    /// shows every difference of a kind of record, else each kind has some examples.
    /// </summary>
    static int Records(List<string> filters, List<string> options)
    {
        var only = options.Where(o => o.StartsWith("--kind=", StringComparison.Ordinal)).Select(o => o[7..]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..])).FirstOrDefault(only.Count > 0 ? 200 : 3);
        var names = XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).Where(n => File.Exists(XlsTruth.SavedOf(n))).ToList();
        var counts = new SortedDictionary<string, (long Same, long Other)>(StringComparer.Ordinal);
        var examples = new Dictionary<string, List<string>>();
        var (failed, done) = (0, 0);
        Parallel.ForEach(names, new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
        {
            XlsRecords ours, theirs;
            try
            {
                using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
                book.Culture = Spoken(options);
                ours = new XlsRecords(book.ToArray(WorkbookFormat.Excel97));
                theirs = new XlsRecords(File.ReadAllBytes(XlsTruth.SavedOf(name)));
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                lock (counts)
                {
                    failed++;
                    Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
                }
                return;
            }
            lock (counts)
            {
                done++;
                var shown = new HashSet<string>();
                XlsRecords.Compare(ours, theirs, (kind, same) =>
                {
                    var (a, b) = counts.GetValueOrDefault(kind);
                    counts[kind] = same ? (a + 1, b) : (a, b + 1);
                }, (kind, place, mine, excel) =>
                {
                    if (only.Count > 0 ? !only.Contains(kind) : !shown.Add(kind))
                        return;
                    if (!examples.TryGetValue(kind, out var list))
                        examples[kind] = list = [];
                    if (list.Count < most)
                        list.Add($"{name} {place}: ours {Short(mine)}, Excel's {Short(excel)}");
                });
            }
        });
        foreach (var (kind, (same, other)) in counts)
        {
            if (only.Count > 0 && !only.Contains(kind))
                continue;
            Console.WriteLine($"  {kind,-22} {same,8} same {other,8} otherwise");
            foreach (var example in examples.GetValueOrDefault(kind) ?? [])
                Console.WriteLine("      " + example);
        }
        Console.WriteLine($"xlswrite records: {done} workbooks, {failed} failed");
        return failed == 0 ? 0 : 1;

        static string Short(string text) => text.Length > 240 ? text[..240] + "…" : text;
    }

    /// <summary>Excel saves the .xlsx and .xlsm of a folder as .xls and its .xls as .xlsx, into the subfolder "excel".</summary>
    [SupportedOSPlatform("windows")]
    static int Excel(string folder, List<string> options)
    {
        var target = Path.Combine(folder, "excel");
        Directory.CreateDirectory(target);
        var password = Password(options);
        return Convert(Directory.GetFiles(folder).Where(f => Path.GetExtension(f) is ".xlsx" or ".xlsm" or ".xls" or ".xlsb").Order(StringComparer.Ordinal)
            .Select(f => (f, Path.Combine(target, Path.GetFileName(f) + (Path.GetExtension(f) == ".xls" ? ".xlsx" : ".xls")))), options.Contains("--redo"), password);
    }

    /// <summary>Where our .xls of a workbook stands, and the .xlsx Excel made of it.</summary>
    static string OursOf(string name) => Path.Combine(Repo.Artifacts, "formats", "xls", "ours", name.Replace('/', Path.DirectorySeparatorChar) + ".xls");

    /// <summary>Writes the chosen workbooks as .xls and has Excel open them and save them as .xlsx.</summary>
    [SupportedOSPlatform("windows")]
    static int Ask(List<string> filters, List<string> options)
    {
        var work = new List<(string From, string To)>();
        foreach (var name in XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).Where(n => File.Exists(XlsTruth.ResavedOf(n))))
        {
            var path = OursOf(name);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            using var book = Workbook.Open(Repo.File(name), Repo.Password(name));
            book.Culture = Spoken(options);
            File.WriteAllBytes(path, book.ToArray(WorkbookFormat.Excel97));
            work.Add((path, path + ".xlsx"));
        }
        return Convert(work, true, null);
    }

    /// <summary>What Excel made of our .xls against what it made of its own of the same workbooks.</summary>
    static int Asked(List<string> filters, List<string> options)
    {
        var only = options.Where(o => o.StartsWith("--kind=", StringComparison.Ordinal)).Select(o => o[7..]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..])).FirstOrDefault(only.Count > 0 ? 100 : 3);
        var categories = new SortedDictionary<string, (int Books, long Items, List<string> Notes)>(StringComparer.Ordinal);
        var (done, alike, failed) = (0, 0, 0);
        long cells = 0, same = 0;
        foreach (var name in XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))))
        {
            if (!File.Exists(OursOf(name) + ".xlsx") || !File.Exists(XlsTruth.ResavedOf(name)))
                continue;
            try
            {
                using var ours = Workbook.Open(File.ReadAllBytes(OursOf(name) + ".xlsx"));
                using var excel = Workbook.Open(File.ReadAllBytes(XlsTruth.ResavedOf(name)));
                foreach (var sheet in ours.Sheets.Concat(excel.Sheets))
                    sheet.Load();
                var (all, equal, differences, notes) = XlsCheck.Held(ours, excel);
                done++;
                (cells, same) = (cells + all, same + equal);
                if (differences.Count == 0)
                    alike++;
                foreach (var (category, count) in differences)
                {
                    if (!categories.TryGetValue(category, out var entry))
                        entry = (0, 0, []);
                    entry.Notes.AddRange(notes.Where(n => n.StartsWith("[" + category + "]", StringComparison.Ordinal)).Take(only.Count > 0 ? 12 : 1).Select(n => $"{name}: {n[(category.Length + 3)..]}"));
                    categories[category] = (entry.Books + 1, entry.Items + count, entry.Notes);
                }
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                failed++;
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message}");
            }
        }
        Report(categories, only, most);
        Console.WriteLine($"xlswrite asked: {done} workbooks, {alike} alike in every respect, {failed} failed; {cells:N0} cells, {same:N0} the same");
        return 0;
    }

    static void Report(SortedDictionary<string, (int Books, long Items, List<string> Notes)> categories, HashSet<string> only, int most)
    {
        foreach (var (category, (books, items, notes)) in categories)
        {
            if (only.Count > 0 && !only.Contains(category))
                continue;
            Console.WriteLine($"  {category}: {items:N0} differences in {books} workbooks");
            foreach (var note in notes.Order(StringComparer.Ordinal).Take(most))
                Console.WriteLine($"      {note}");
        }
    }

    static string? Password(List<string> options) => options.Where(o => o.StartsWith("--password=", StringComparison.Ordinal)).Select(o => o[11..]).FirstOrDefault();

    /// <summary>Has Excel open workbooks and save each in the other format; tells what the window's title says, where Excel shows that it repaired a file.</summary>
    [SupportedOSPlatform("windows")]
    static int Convert(IEnumerable<(string From, string To)> all, bool redo, string? password)
    {
        var work = all.Where(f => redo || !File.Exists(f.To)).ToList();
        var failed = 0;
        foreach (var batch in work.Chunk(20))
        {
            using var turn = new ExcelTurn();
            if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
            {
                Console.Error.WriteLine("xlswrite: other runs have held Excel for 30 minutes; try again.");
                return 1;
            }
            ExcelSession? excel = null;
            try
            {
                foreach (var (from, to) in batch)
                {
                    try
                    {
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
                        var session = excel;
                        File.Delete(to);
                        var caption = session.Step(() =>
                        {
                            dynamic book = session.Open(from, password);
                            try
                            {
                                var said = "";
                                try { said = (string)book.Windows[1].Caption; }
                                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
                                try { book.CheckCompatibility = false; } catch (COMException) { }
                                ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(to)), ("FileFormat", to.EndsWith(".xls", StringComparison.Ordinal) ? XlsTruth.Excel8 : XlsTruth.OpenXmlWorkbook), .. password == null || !to.EndsWith(".xls", StringComparison.Ordinal) ? [] : new (string, object)[] { ("Password", password) }]);
                                session.WaitReady();
                                return said;
                            }
                            finally
                            {
                                ExcelSession.Close(book);
                            }
                        });
                        Console.WriteLine($"  {Path.GetFileName(from)}: {caption}");
                    }
                    catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
                    {
                        failed++;
                        Console.WriteLine($"  {Path.GetFileName(from)}: failed: {(e.InnerException ?? e).Message}");
                        if (excel is { Broken: true })
                            excel = null;
                        else if (excel != null)
                        {
                            // One that takes no calls any more (busy with pivot tables it refreshes) gives way to a new one.
                            try
                            {
                                excel.WaitReady();
                                excel.CloseAll();
                            }
                            catch (Exception still) when (ExcelSession.IsBusy(still))
                            {
                                excel.Dispose();
                                excel = null;
                            }
                        }
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        Console.WriteLine($"xlswrite: {work.Count - failed} saved, {failed} failed");
        return failed == 0 ? 0 : 1;
    }
}
