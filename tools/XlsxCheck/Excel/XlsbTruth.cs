using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text.Json;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>
/// Has Excel make the files the check of binary workbooks holds the engine against. Each chosen corpus workbook is
/// opened and saved as .xlsb (excel.xlsb), and that file is opened and saved as .xlsx again (excel.xlsx): Excel's own
/// round trip. Each project's binary workbook is opened and saved as .xlsx (excel.xlsx). What happened is noted in
/// excel.json beside them: Excel's version, and the window's caption, which says where Excel had to repair a file.
/// The same is asked of the files the engine wrote (<see cref="Open"/>).
/// </summary>
[SupportedOSPlatform("windows")]
public static class XlsbTruth
{
    // XlFileFormat
    const int Xlsb = 50, Xlsx = 51;

    public static int Run(List<string> filters, bool redo)
    {
        var work = new List<(string Key, string Source, bool Binary)>();
        foreach (var name in XlsbBooks.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))))
            work.Add(("corpus/" + name, Repo.File(name), false));
        foreach (var name in XlsbBooks.Projects().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase))))
            work.Add(("projects/" + name, XlsbBooks.ProjectFile(name), true));
        work = work.Where(w => redo || !File.Exists(Path.Combine(XlsbBooks.Folder(w.Key), "excel.json"))).ToList();
        if (work.Count == 0)
        {
            Console.WriteLine("xlsb truth: every file made before, nothing to do");
            return 0;
        }
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (made, failed) = (0, 0);
        // A batch at a time, Excel given back between them, so that other runs get their turn.
        foreach (var batch in work.Chunk(25))
        {
            using var turn = Turn();
            if (turn == null)
                return 1;
            ExcelSession? excel = null;
            try
            {
                foreach (var (key, source, binary) in batch)
                {
                    var folder = XlsbBooks.Folder(key);
                    Directory.CreateDirectory(folder);
                    if (binary && Unopened(source) is { } why)
                    {
                        File.WriteAllText(Path.Combine(folder, "excel.json"), JsonSerializer.Serialize(new Dictionary<string, object?> { ["skipped"] = why }) + "\n");
                        Console.WriteLine($"  {key}: skipped, {why}");
                        continue;
                    }
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                    var answer = new Dictionary<string, object?> { ["excel"] = excel.Version };
                    try
                    {
                        if (binary)
                        {
                            answer["open"] = SaveAs(excel, source, Path.Combine(folder, "excel.xlsx"), Xlsx);
                        }
                        else
                        {
                            answer["save"] = SaveAs(excel, source, Path.Combine(folder, "excel.xlsb"), Xlsb);
                            answer["open"] = SaveAs(excel, Path.Combine(folder, "excel.xlsb"), Path.Combine(folder, "excel.xlsx"), Xlsx);
                        }
                        made++;
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        answer["error"] = e.Message;
                        failed++;
                        if (excel.Broken)
                            excel = null;
                        else
                        {
                            try { excel.CloseAll(); }
                            catch (Exception) { excel.Dispose(); excel = null; }
                        }
                    }
                    File.WriteAllText(Path.Combine(folder, "excel.json"), JsonSerializer.Serialize(answer) + "\n");
                    Console.WriteLine($"  {key}: {(answer.ContainsKey("error") ? "failed: " + answer["error"] : "made")}");
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        Console.WriteLine($"xlsb truth: {made} made, {failed} failed, {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    /// <summary>
    /// Has Excel open a file and save it in a format; says what the window's caption was (where Excel repaired the file it
    /// says so there), how many sheets Excel found and whether it found macros. A password opens the file and is not kept.
    /// Some shared workbooks Excel neither saves nor closes any more, its own no more than others: the first of its
    /// complaints is the answer, and "close" says of one it saved that this Excel is to be given up.
    /// </summary>
    public static Dictionary<string, object?> SaveAs(ExcelSession excel, string source, string target, int format, string? password = null)
    {
        if (File.Exists(target))
            File.Delete(target);
        return excel.Step(() =>
        {
            dynamic book = excel.Open(source, password);
            var facts = new Dictionary<string, object?>();
            try
            {
                try { facts["caption"] = (string)book.Windows[1].Caption; }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
                facts["sheets"] = (int)book.Sheets.Count;
                facts["macros"] = (bool)book.HasVBProject;
                ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(target)), ("FileFormat", (object)format), .. password != null ? new (string, object)[] { ("Password", "") } : []]);
            }
            catch (Exception)
            {
                try { ExcelSession.Close(book); }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
                throw;
            }
            try { ExcelSession.Close(book); }
            catch (Exception e) when (!excel.Broken && e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { facts["close"] = e.Message; }
            return facts;
        });
    }

    /// <summary>Why a project's file stays away from Excel: it holds macros or needs a password; null for the others.</summary>
    public static string? Unopened(string path)
    {
        var bytes = File.ReadAllBytes(path);
        if (bytes is [0xD0, 0xCF, ..])
            return "protected with a password";
        try
        {
            using var zip = new System.IO.Compression.ZipArchive(new MemoryStream(bytes, false), System.IO.Compression.ZipArchiveMode.Read);
            if (zip.Entries.Any(e => e.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)))
                return "holds macros";
        }
        catch (InvalidDataException)
        {
            return null;
        }
        return null;
    }

    /// <summary>Whether a caption says that Excel repaired the file (English and German Excel).</summary>
    public static bool Repaired(string? caption) =>
        caption != null && (caption.Contains("[Repaired]", StringComparison.OrdinalIgnoreCase) || caption.Contains("[Repariert]", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Has Excel open files the engine wrote and save each as .xlsx: what it says of each, by the file. Where Excel breaks
    /// off, another is asked once more: it does so with files it opens every other time.
    /// </summary>
    public static Dictionary<string, Dictionary<string, object?>> Open(List<(string Source, string Target)> files, string? password = null)
    {
        var answers = new Dictionary<string, Dictionary<string, object?>>(StringComparer.OrdinalIgnoreCase);
        foreach (var batch in files.Chunk(25))
        {
            using var turn = Turn();
            if (turn == null)
                return answers;
            ExcelSession? excel = null;
            try
            {
                foreach (var (source, target) in batch)
                {
                    for (var again = 0; again < 2; again++)
                    {
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                        var answer = answers[source] = new Dictionary<string, object?> { ["excel"] = excel.Version };
                        try
                        {
                            var facts = SaveAs(excel, source, target, Xlsx, password);
                            answer["open"] = facts;
                            if (facts.ContainsKey("close"))
                            {
                                excel.Dispose();
                                excel = null;
                            }
                            break;
                        }
                        catch (Exception e) when (e is not OutOfMemoryException)
                        {
                            answer["error"] = e.Message;
                            if (excel is { Broken: true })
                            {
                                excel = null;
                                continue;
                            }
                            try { excel?.CloseAll(); }
                            catch (Exception) { excel?.Dispose(); excel = null; }
                            break;
                        }
                    }
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        return answers;
    }

    /// <summary>A turn at Excel, or none within half an hour.</summary>
    static ExcelTurn? Turn()
    {
        var turn = new ExcelTurn();
        if (turn.WaitOne(TimeSpan.FromMinutes(30)))
            return turn;
        Console.Error.WriteLine("xlsb: other runs have held Excel for 30 minutes; try again.");
        turn.Dispose();
        return null;
    }
}
