using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel how it saves workbooks as OpenDocument spreadsheets and how it opens them. Each workbook of the choice
/// (<see cref="OdsBooks"/>) is opened and saved as .ods, that file opened again and saved as .xlsx: what Excel's own
/// round trip through the format keeps. Each of the projects' OpenDocument files is opened and saved as .xlsx: what
/// Excel reads from files other programs wrote. Everything lands under artifacts/xlsx/formats/ods (not committed):
/// excel.ods and excel.xlsx beside answer.json, which says what happened (Excel's version, the hashes of the files, the
/// caption of the window, a failure).
/// </summary>
[SupportedOSPlatform("windows")]
public static class OdsTruth
{
    // XlFileFormat
    public const int OpenDocument = 60, Workbook = 51;

    /// <summary>How many files one turn at Excel takes before it lets other runs have it.</summary>
    const int Batch = 25;

    public static int Run(List<string> filters, bool redo)
    {
        var work = new List<(string Key, Func<string> Source, bool Corpus)>();
        foreach (var name in OdsBooks.Chosen().Where(n => Matches(n, filters)))
            work.Add(("corpus/" + name, () => Repo.File(name), true));
        foreach (var name in OdsBooks.Projects().Where(n => Matches(n, filters)))
            work.Add(("projects/" + name, () => OdsBooks.ProjectFile(name), false));
        work = work.Where(w => redo || !File.Exists(Path.Combine(OdsBooks.Folder(w.Key), "answer.json"))).ToList();
        if (work.Count == 0)
        {
            Console.Error.WriteLine("ods truth: every file answered before, nothing to ask");
            return 0;
        }
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (done, failed) = (0, 0);
        for (var start = 0; start < work.Count; start += Batch)
        {
            using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
            try
            {
                if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
                {
                    Console.Error.WriteLine("ods truth: another run has held Excel for 30 minutes; try again.");
                    return 1;
                }
            }
            catch (AbandonedMutexException)
            {
            }
            ExcelSession? excel = null;
            try
            {
                foreach (var (key, source, corpus) in work.Skip(start).Take(Batch))
                {
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                    var folder = OdsBooks.Folder(key);
                    Directory.CreateDirectory(folder);
                    foreach (var old in new[] { "excel.ods", "excel.xlsx", "answer.json" })
                        File.Delete(Path.Combine(folder, old));
                    var answer = Ask(excel, source(), folder, corpus);
                    File.WriteAllText(Path.Combine(folder, "answer.json"), answer.Json, new UTF8Encoding(false));
                    done++;
                    if (answer.Failed)
                        failed++;
                    if (excel.Broken)
                    {
                        Console.WriteLine($"  over the limit, Excel ended: {key}");
                        excel = null;
                    }
                    else if (answer.Failed)
                    {
                        try { excel.CloseAll(); }
                        catch (Exception) { excel.Dispose(); excel = null; }
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.ReleaseMutex();
            }
            Console.WriteLine($"  {done} of {work.Count} files, {failed} failed, {clock.Elapsed.TotalSeconds:F0} s");
        }
        Console.WriteLine($"ods truth: {done} files asked, {failed} failed; {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    static bool Matches(string name, List<string> filters) => filters.Count == 0 || filters.Any(f => name.Contains(f, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// A corpus workbook saved as .ods and that file saved as .xlsx; a project's file saved as .xlsx. Each step is
    /// noted in the answer: the caption of the window Excel shows the file in says where it had to repair it.
    /// </summary>
    static (string Json, bool Failed) Ask(ExcelSession excel, string source, string folder, bool corpus)
    {
        var buffer = new MemoryStream();
        var failed = false;
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = true }))
        {
            json.WriteStartObject();
            json.WriteString("excel", excel.Version);
            json.WriteString("date", DateTime.Now.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture));
            json.WriteString("source", Hash(File.ReadAllBytes(source)));
            var ods = Path.Combine(folder, "excel.ods");
            var xlsx = Path.Combine(folder, "excel.xlsx");
            try
            {
                if (corpus)
                {
                    // Into a copy of its own under the workbook's name: Excel may show the name in what it writes.
                    var copy = Path.Combine(folder, "original" + Path.GetExtension(source));
                    File.Copy(source, copy, overwrite: true);
                    try
                    {
                        Step(excel, copy, ods, OpenDocument, json, "saved");
                    }
                    finally
                    {
                        File.Delete(copy);
                    }
                    json.WriteString("ods", Hash(File.ReadAllBytes(ods)));
                    Step(excel, ods, xlsx, Workbook, json, "opened");
                }
                else
                {
                    var copy = Path.Combine(folder, "original" + Path.GetExtension(source));
                    File.Copy(source, copy, overwrite: true);
                    try
                    {
                        Step(excel, copy, xlsx, Workbook, json, "opened");
                    }
                    finally
                    {
                        File.Delete(copy);
                    }
                }
                json.WriteString("xlsx", Hash(File.ReadAllBytes(xlsx)));
            }
            catch (Exception e) when (e is COMException or IOException or InvalidCastException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException
                                          or System.Reflection.TargetInvocationException or UnauthorizedAccessException)
            {
                failed = true;
                json.WriteString("error", Short((e is System.Reflection.TargetInvocationException { InnerException: { } inner } ? inner : e).Message));
            }
            json.WriteEndObject();
        }
        return (Encoding.UTF8.GetString(buffer.ToArray()) + "\n", failed);
    }

    /// <summary>Has Excel open a file and save it as .xlsx; gives the caption of the window it showed the file in, which says where it had to repair it.</summary>
    public static string Resave(ExcelSession excel, string from, string to)
    {
        var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer))
        {
            json.WriteStartObject();
            Step(excel, from, to, Workbook, json, "opened");
            json.WriteEndObject();
        }
        using var read = JsonDocument.Parse(buffer.ToArray());
        return read.RootElement.GetProperty("opened").GetString() ?? "";
    }

    /// <summary>Opens a file and saves it in a format; the caption Excel gives the opened file is noted under the key.</summary>
    static void Step(ExcelSession excel, string from, string to, int format, Utf8JsonWriter json, string key)
    {
        excel.Step(() =>
        {
            var book = excel.OpenInEnglish(from, local: false);
            try
            {
                try
                {
                    json.WriteString(key, (string)((dynamic)book).Windows[1].Caption);
                }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or System.Reflection.TargetInvocationException)
                {
                    json.WriteString(key, "");
                }
                ExcelSession.Call(book, "SaveAs", [("Filename", Path.GetFullPath(to)), ("FileFormat", format)]);
            }
            finally
            {
                ExcelSession.Close(book);
            }
            return 0;
        });
    }

    public static string Hash(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes))[..16];

    static string Short(string text) => text.Length <= 300 ? text.ReplaceLineEndings(" ") : text[..300].ReplaceLineEndings(" ") + "…";
}
