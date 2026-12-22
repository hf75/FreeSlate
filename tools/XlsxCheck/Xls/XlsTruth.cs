using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using XlsxCheck.Excel;

namespace XlsxCheck.Xls;

/// <summary>
/// What Excel makes of Excel 97-2003 workbooks: each chosen corpus workbook (see <see cref="XlsChoice"/>) Excel saves as
/// .xls, then opens that file and saves it as .xlsx again (its own round trip through the format); each of the projects'
/// .xls files it opens and saves as .xlsx. The files land under artifacts/xlsx/formats/xls (not committed), each with
/// a .json of what happened beside it. One Excel at a time on this machine (the mutex of the other runs), taken for a
/// batch of files and given back between batches.
/// </summary>
[SupportedOSPlatform("windows")]
public static class XlsTruth
{
    // XlFileFormat
    public const int Excel8 = 56, OpenXmlWorkbook = 51;

    const int Batch = 25;

    /// <summary>Where Excel's files for the format are kept.</summary>
    public static string Folder => Path.Combine(Repo.Artifacts, "formats", "xls");

    /// <summary>The .xls Excel saved of a corpus workbook.</summary>
    public static string SavedOf(string name) => Path.Combine(Folder, "corpus", name.Replace('/', Path.DirectorySeparatorChar) + ".xls");

    /// <summary>The .xlsx Excel saved of that .xls.</summary>
    public static string ResavedOf(string name) => SavedOf(name) + ".xlsx";

    /// <summary>The .xlsx Excel saved of one of the projects' .xls files.</summary>
    public static string ConvertedOf(string name) => Path.Combine(Folder, "projects", name.Replace('/', Path.DirectorySeparatorChar) + ".xlsx");

    /// <summary>What happened to a file: beside it, as .json.</summary>
    public static string AnswerOf(string file) => file + ".json";

    public static int Run(List<string> filters, bool redo, bool projects, bool corpus)
    {
        var work = new List<(string Name, bool Project)>();
        if (corpus)
            work.AddRange(XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase)))
                .Where(n => redo || !File.Exists(AnswerOf(SavedOf(n)))).Select(n => (n, false)));
        if (projects)
            work.AddRange(XlsBooks.All().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase)))
                .Where(n => redo || !File.Exists(AnswerOf(ConvertedOf(n)))).Select(n => (n, true)));
        if (work.Count == 0)
        {
            Console.WriteLine("xlstruth: every file answered before, nothing to ask");
            return 0;
        }
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (done, failed, skipped) = (0, 0, 0);
        for (var start = 0; start < work.Count; start += Batch)
        {
            var batch = work.Skip(start).Take(Batch).ToList();
            using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
            try
            {
                if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
                {
                    Console.Error.WriteLine("xlstruth: another run has held Excel for 30 minutes; try again.");
                    return 1;
                }
            }
            catch (AbandonedMutexException)
            {
            }
            try
            {
                ExcelSession? excel = null;
                try
                {
                    foreach (var (name, project) in batch)
                    {
                        var answer = project ? ConvertProject(ref excel, name) : RoundTrip(ref excel, name);
                        if (answer.Skipped)
                            skipped++;
                        else if (answer.Failure != null)
                            failed++;
                        else
                            done++;
                    }
                }
                finally
                {
                    excel?.Dispose();
                }
            }
            finally
            {
                turn.ReleaseMutex();
            }
            Console.WriteLine($"  {Math.Min(start + Batch, work.Count)} of {work.Count}, {clock.Elapsed.TotalSeconds:F0} s");
        }
        Console.WriteLine($"xlstruth: {done} saved, {failed} failed, {skipped} skipped, {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    sealed record Answer(bool Skipped, string? Failure);

    /// <summary>Excel's own round trip: the corpus workbook saved as .xls, that file opened and saved as .xlsx.</summary>
    static Answer RoundTrip(ref ExcelSession? excel, string name)
    {
        var saved = SavedOf(name);
        var resaved = ResavedOf(name);
        Directory.CreateDirectory(Path.GetDirectoryName(saved)!);
        var facts = new Dictionary<string, object?>();
        string? failure = null;
        try
        {
            excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(4) };
            var session = excel;
            facts["excel"] = session.Version;
            Delete(saved);
            Delete(resaved);
            session.Step(() =>
            {
                dynamic book = session.Open(Repo.File(name));
                try
                {
                    try { book.CheckCompatibility = false; } catch (COMException) { }
                    ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(saved)), ("FileFormat", Excel8)]);
                }
                finally
                {
                    ExcelSession.Close(book);
                }
                return 0;
            });
            facts["saved"] = Hash(saved);
            Reopen(session, saved, resaved, facts);
        }
        catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
        {
            failure = (e.InnerException ?? e).Message;
            facts["error"] = failure;
            excel = Recover(excel);
        }
        Write(AnswerOf(saved), facts);
        Console.WriteLine($"    {name}: {(failure == null ? "saved" : "failed: " + failure)}");
        return new Answer(false, failure);
    }

    /// <summary>One of the projects' .xls files opened by Excel and saved as .xlsx.</summary>
    static Answer ConvertProject(ref ExcelSession? excel, string name)
    {
        var path = XlsBooks.File(name);
        var converted = ConvertedOf(name);
        Directory.CreateDirectory(Path.GetDirectoryName(converted)!);
        var facts = new Dictionary<string, object?>();
        if (XlsBooks.Refused(path) is { } reason)
        {
            facts["skipped"] = reason;
            Write(AnswerOf(converted), facts);
            return new Answer(true, null);
        }
        string? failure = null;
        try
        {
            excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(4) };
            facts["excel"] = excel.Version;
            Delete(converted);
            Reopen(excel, path, converted, facts);
        }
        catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
        {
            failure = (e.InnerException ?? e).Message;
            facts["error"] = failure;
            excel = Recover(excel);
        }
        Write(AnswerOf(converted), facts);
        Console.WriteLine($"    {name}: {(failure == null ? "converted" : "failed: " + failure)}");
        return new Answer(false, failure);
    }

    /// <summary>Opens an .xls and saves it as .xlsx, noting the window's caption (where Excel says it repaired the file).</summary>
    public static void Reopen(ExcelSession session, string xls, string xlsx, Dictionary<string, object?> facts)
    {
        session.Step(() =>
        {
            dynamic book = session.Open(xls);
            try
            {
                try { facts["caption"] = (string)book.Windows[1].Caption; }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
                facts["sheets"] = (int)book.Sheets.Count;
                try { book.CheckCompatibility = false; } catch (COMException) { }
                ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(xlsx)), ("FileFormat", OpenXmlWorkbook)]);
            }
            finally
            {
                ExcelSession.Close(book);
            }
            return 0;
        });
        facts["resaved"] = Hash(xlsx);
    }

    static ExcelSession? Recover(ExcelSession? excel)
    {
        if (excel == null)
            return null;
        if (excel.Broken)
            return null;
        try
        {
            excel.CloseAll();
            return excel;
        }
        catch (Exception)
        {
            excel.Dispose();
            return null;
        }
    }

    static void Delete(string path)
    {
        if (File.Exists(path))
            File.Delete(path);
    }

    static string? Hash(string path) =>
        File.Exists(path) ? Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path)))[..16] : null;

    static void Write(string path, Dictionary<string, object?> facts)
    {
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            foreach (var (key, value) in facts)
            {
                switch (value)
                {
                    case null: json.WriteNull(key); break;
                    case int number: json.WriteNumber(key, number); break;
                    case bool flag: json.WriteBoolean(key, flag); break;
                    default: json.WriteString(key, value.ToString()); break;
                }
            }
            json.WriteEndObject();
        }
        File.WriteAllBytes(path, buffer.ToArray());
    }
}

/// <summary>The projects' Excel 97-2003 workbooks (see `fetch --xls`), named "&lt;source&gt;/…" by their place in that folder.</summary>
public static class XlsBooks
{
    public static List<string> All()
    {
        if (!Directory.Exists(Repo.ExternalXls))
            return [];
        var names = Directory.GetFiles(Repo.ExternalXls, "*.xls", SearchOption.AllDirectories)
            .Where(f => Path.GetExtension(f).Equals(".xls", StringComparison.OrdinalIgnoreCase))
            .Select(f => Path.GetRelativePath(Repo.ExternalXls, f).Replace('\\', '/')).ToList();
        names.Sort(StringComparer.Ordinal);
        return names;
    }

    public static string File(string name) => Path.Combine(Repo.ExternalXls, name.Replace('/', Path.DirectorySeparatorChar));

    /// <summary>
    /// Why Excel is not to open a file, null where it may: one made to break its readers (by its name), one protected
    /// by a password, one with macros (a VBA project or macro sheets), and what is no compound file at all.
    /// </summary>
    public static string? Refused(string path)
    {
        if (XlsChoice.Hostile().IsMatch(Path.GetFileName(path)) || XlsChoice.Hostile().IsMatch(path.Replace('\\', '/')))
            return "a fuzzing or exploit test file";
        byte[] bytes;
        try
        {
            bytes = System.IO.File.ReadAllBytes(path);
        }
        catch (IOException e)
        {
            return e.Message;
        }
        if (!FreeSlate.Opc.CompoundFile.IsCompoundFile(bytes))
            return "no compound file";
        FreeSlate.Opc.CompoundFile file;
        try
        {
            file = new FreeSlate.Opc.CompoundFile(bytes);
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            return "a damaged compound file";
        }
        var streams = file.Streams.ToList();
        if (streams.Any(s => s is "_VBA_PROJECT" or "dir" or "PROJECT" or "VBA"))
            return "macros (a VBA project)";
        var stream = file.Read("Workbook") ?? file.Read("Book");
        if (stream == null)
            return "no workbook stream";
        // The first records of the globals: a password (FilePass) comes right after the BOF; macro sheets show in BoundSheet.
        for (var at = 0; at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            if (type == 0x002F)
                return "protected by a password";
            if (type == 0x0085 && at + 4 + 6 <= stream.Length && (stream[at + 4 + 5] is 0x01 or 0x06))
                return "macros (a macro sheet)";
            if (type == 0x000A)
                break;
            at += 4 + size;
        }
        return null;
    }
}
