using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// What Excel makes of the workbooks with drawings when it saves them as .xls, and of that file when it opens it again:
/// the truth the engine's .xls are held against. The files land under artifacts/xlsdraw of this checkout (not committed).
/// </summary>
public static class DrawTruth
{
    public static string Folder => Path.Combine(Repo.Root, "artifacts", "xlsdraw");

    static string Place(string folder, string name) => Path.Combine(Folder, folder, name.Replace('/', Path.DirectorySeparatorChar).Replace(':', '_'));

    /// <summary>The .xls Excel saved of a workbook, and the .xlsx it saved of that.</summary>
    public static string ExcelOf(string name) => Place("excel", name) + ".xls";

    /// <summary>The engine's .xls of a workbook, and beside it (.xlsx) what Excel saved of that.</summary>
    public static string OursOf(string name) => Place("ours", name) + ".xls";

    /// <summary>The file of a workbook: one of the corpus by its name, or one of the probes of this check in artifacts/xlsdraw/probes.</summary>
    public static string FileOf(string name) => name.StartsWith("probes/", StringComparison.Ordinal) ? Path.Combine(Folder, name) : Repo.File(name);

    /// <summary>The workbooks with something in a drawing, and the probes; none with macros, passwords or a name that says it is meant to do harm.</summary>
    public static List<string> Books(List<string> filters)
    {
        var probes = Path.Combine(Folder, "probes");
        var names = Repo.Workbooks().Where(n => Path.GetExtension(n).ToLowerInvariant() is not (".xlsm" or ".xltm") && Repo.Password(n) == null && !XlsChoice.Hostile().IsMatch(n)).ToList();
        if (Directory.Exists(probes))
            names.AddRange(Directory.GetFiles(probes, "*.xlsx").Select(f => "probes/" + Path.GetFileName(f)));
        return [.. names.Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))).Where(Drawn)];
    }

    static bool Drawn(string name)
    {
        try
        {
            var file = new FileInfo(FileOf(name));
            if (file.Length > 12_000_000)
                return false;
            using var zip = ZipFile.OpenRead(file.FullName);
            return zip.Entries.Any(e => e.FullName.Replace('\\', '/').ToLowerInvariant() is var part
                && (part.Contains("/drawings/") || part.Contains("/chartsheets/") || part.Contains("/comments") || part.Contains("/ctrlprops/") || part.Contains("/embeddings/") || part.Contains("/activex/")));
        }
        catch (Exception e) when (e is InvalidDataException or IOException)
        {
            return false;
        }
    }

    /// <summary>Has Excel save each as .xls and open that again.</summary>
    [SupportedOSPlatform("windows")]
    public static int Run(List<string> filters, bool redo) =>
        Convert([.. Books(filters).Select(n => (FileOf(n), ExcelOf(n)))], redo);

    /// <summary>Writes the workbooks as .xls; the files written, and how many could not be.</summary>
    public static (List<string> Written, int Failed) Make(List<string> filters)
    {
        var (written, failed) = (new System.Collections.Concurrent.ConcurrentBag<string>(), 0);
        Parallel.ForEach(Books(filters), new ParallelOptions { MaxDegreeOfParallelism = 4 }, name =>
        {
            var to = OursOf(name);
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(to)!);
                foreach (var old in (string[])[to, to + ".xlsx", to + ".failed"])
                    File.Delete(old);
                using var book = Workbook.Open(FileOf(name), name.StartsWith("probes/", StringComparison.Ordinal) ? null : Repo.Password(name));
                // What a file leaves out Excel takes from its own language, the width of the columns among it.
                book.Culture = Culture.Get("de-DE");
                File.WriteAllBytes(to, book.ToArray(WorkbookFormat.Excel97));
                written.Add(name);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                Interlocked.Increment(ref failed);
                Console.WriteLine($"  {name}: {e.GetType().Name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
            }
        });
        Console.WriteLine($"xlsdraw: {written.Count} written, {failed} failed");
        return ([.. written.Order(StringComparer.Ordinal)], failed);
    }

    /// <summary>Writes the workbooks as .xls and has Excel open and save them again.</summary>
    /// <param name="rest">Whether to go on with the files an earlier run has written and not asked about.</param>
    [SupportedOSPlatform("windows")]
    public static int Ask(List<string> filters, bool rest) =>
        Convert([.. (rest ? Books(filters).Where(n => File.Exists(OursOf(n))) : Make(filters).Written).Select(n => (OursOf(n), OursOf(n)))], redo: !rest);

    /// <summary>Has Excel save workbooks as .xls (where the first name is no .xls already) and the .xls as .xlsx.</summary>
    [SupportedOSPlatform("windows")]
    public static int Convert(List<(string From, string Xls)> all, bool redo)
    {
        var work = all.Where(f => redo || !File.Exists(f.Xls + ".xlsx") && !File.Exists(f.Xls + ".failed")).ToList();
        var failed = 0;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        for (var next = 0; next < work.Count;)
        {
            using var turn = new ExcelTurn();
            if (!turn.WaitOne(TimeSpan.FromMinutes(40)))
            {
                Console.Error.WriteLine("xlsdraw: other runs have held Excel for 40 minutes; try again.");
                return 1;
            }
            var held = System.Diagnostics.Stopwatch.StartNew();
            ExcelSession? excel = null;
            try
            {
                for (; next < work.Count && held.Elapsed < TimeSpan.FromSeconds(150); next++)
                {
                    var (from, xls) = work[next];
                    Directory.CreateDirectory(Path.GetDirectoryName(xls)!);
                    File.Delete(xls + ".failed");
                    try
                    {
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
                        var session = excel;
                        if (from != xls)
                            session.Step(() => Save(session, from, xls, XlsTruth.Excel8));
                        session.Step(() => Save(session, xls, xls + ".xlsx", XlsTruth.OpenXmlWorkbook));
                    }
                    catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
                    {
                        failed++;
                        var said = (e.InnerException ?? e).Message;
                        Console.WriteLine($"  {Path.GetRelativePath(Folder, xls)}: failed: {said}");
                        File.WriteAllText(xls + ".failed", said);
                        excel = Recovered(excel);
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
            Console.WriteLine($"  {next} of {work.Count}, {clock.Elapsed.TotalSeconds:F0} s");
        }
        Console.WriteLine($"xlsdraw: {work.Count - failed} saved, {failed} failed");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>The session after a failed step: the same with nothing open, or none where Excel no longer answers.</summary>
    [SupportedOSPlatform("windows")]
    static ExcelSession? Recovered(ExcelSession? excel)
    {
        if (excel == null || excel.Broken)
            return null;
        try
        {
            excel.WaitReady();
            excel.CloseAll();
            return excel;
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException)
        {
            excel.Dispose();
            return null;
        }
    }

    /// <summary>Opens a workbook and saves it as another; the title of its window says where Excel repaired it.</summary>
    [SupportedOSPlatform("windows")]
    static int Save(ExcelSession session, string from, string to, int format)
    {
        File.Delete(to);
        dynamic book = session.Open(from);
        try
        {
            var title = "";
            try { title = (string)book.Windows[1].Caption; }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            if (title.Contains('[', StringComparison.Ordinal) && title.Contains("epar", StringComparison.Ordinal))
                Console.WriteLine($"  {Path.GetRelativePath(Folder, from)}: {title}");
            session.WaitReady();
            try { book.CheckCompatibility = false; } catch (COMException) { }
            ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(to)), ("FileFormat", format)]);
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return 0;
    }
}
