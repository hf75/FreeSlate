using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Text.Json;
using XlsxCheck.Excel;
using DataObject = System.Runtime.InteropServices.ComTypes.IDataObject;

namespace XlsxCheck.Xls;

/// <summary>
/// What Excel makes of the formats before Excel 97: each chosen corpus workbook (see <see cref="XlsChoice"/>) Excel
/// saves as a workbook of Excel 5.0/95, then opens that file and saves it as .xlsx. The formats of Excel 2, 3 and 4 it
/// no longer saves, and it does not open them as it is set up; but its workbooks still hand out the sheet in front in
/// them, as data for other programs (OLE's data interface, without the clipboard), and that is kept for the first sheets
/// of each workbook. The files land under artifacts/xlsx/formats/xls5 (not committed): NAME.xls, NAME.xls.xlsx and
/// NAME.1.biff2, .biff3, .biff4 for the first sheet, with a .json of what happened. One Excel at a time on this
/// machine, taken for a batch of files and given back between batches.
/// </summary>
[SupportedOSPlatform("windows")]
public static class OlderTruth
{
    // XlFileFormat
    const int Excel5 = 39;

    /// <summary>How long Excel is kept for one turn before the others get theirs.</summary>
    static readonly TimeSpan Turn = TimeSpan.FromSeconds(150);

    /// <summary>How many sheets of a workbook are asked for in the formats that hold one sheet.</summary>
    const int MostSheets = 4;

    public static string Folder => Path.Combine(Repo.Artifacts, "formats", "xls5");

    /// <summary>The workbook of Excel 5.0/95 Excel saved of a corpus workbook.</summary>
    public static string SavedOf(string name) => Path.Combine(Folder, "corpus", name.Replace('/', Path.DirectorySeparatorChar) + ".xls");

    /// <summary>The .xlsx Excel saved of that file.</summary>
    public static string ResavedOf(string name) => SavedOf(name) + ".xlsx";

    /// <summary>A sheet of a corpus workbook (numbered from 1 among all sheets) in the format of Excel 2, 3 or 4.</summary>
    public static string SheetOf(string name, int sheet, int version) =>
        Path.Combine(Folder, "corpus", name.Replace('/', Path.DirectorySeparatorChar) + $".{sheet}.biff{version}");

    public static int Run(List<string> filters, bool redo)
    {
        var work = XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase)))
            .Where(n => redo || !File.Exists(XlsTruth.AnswerOf(SavedOf(n)))).ToList();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (failed, next) = (0, 0);
        while (next < work.Count)
        {
            if (!InTurn(session =>
                {
                    var turn = System.Diagnostics.Stopwatch.StartNew();
                    while (next < work.Count && turn.Elapsed < Turn)
                    {
                        if (!Save(ref session, work[next++]))
                            failed++;
                    }
                    return session;
                }))
                return 1;
            Console.WriteLine($"  {next} of {work.Count}, {clock.Elapsed.TotalSeconds:F0} s");
        }
        Console.WriteLine($"older truth: {work.Count - failed} of {work.Count} saved, {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    /// <summary>Workbooks with conditional formats Excel ended over: after three of them the others are left out.</summary>
    static int ended;

    /// <summary>Whether a sheet of a workbook has conditional formats, over which Excel 16.0.20625 ends when it writes the older formats (measured).</summary>
    static bool HasConditionalFormats(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        foreach (var entry in zip.Entries.Where(e => e.FullName.Contains("worksheets/", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            using var reader = new StreamReader(entry.Open());
            if (reader.ReadToEnd().Contains("conditionalFormatting", StringComparison.Ordinal))
                return true;
        }
        return false;
    }

    /// <summary>Has Excel for the time of some work: waits for the machine's one turn, gives it back afterwards.</summary>
    public static bool InTurn(Func<ExcelSession?, ExcelSession?> work)
    {
        using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
        try
        {
            if (!turn.WaitOne(TimeSpan.FromMinutes(45)))
            {
                Console.Error.WriteLine("older: another run has held Excel for 45 minutes; try again.");
                return false;
            }
        }
        catch (AbandonedMutexException)
        {
        }
        try
        {
            work(null)?.Dispose();
            return true;
        }
        finally
        {
            turn.ReleaseMutex();
        }
    }

    static bool Save(ref ExcelSession? excel, string name)
    {
        var saved = SavedOf(name);
        Directory.CreateDirectory(Path.GetDirectoryName(saved)!);
        var facts = new Dictionary<string, object?>();
        string? failure = null;
        var conditional = HasConditionalFormats(Repo.File(name));
        if (conditional && ended >= 3)
        {
            facts["error"] = failure = "left out: Excel ends over conditional formats";
            Write(XlsTruth.AnswerOf(saved), facts);
            Console.WriteLine($"    {name}: {failure}");
            return false;
        }
        try
        {
            excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
            var session = excel;
            facts["excel"] = session.Version;
            File.Delete(saved);
            File.Delete(ResavedOf(name));
            session.Step(() =>
            {
                dynamic book = session.Open(Repo.File(name));
                try
                {
                    try { book.CheckCompatibility = false; } catch (COMException) { }
                    ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(saved)), ("FileFormat", Excel5)]);
                }
                finally
                {
                    ExcelSession.Close(book);
                }
                return 0;
            });
            XlsTruth.Reopen(session, saved, ResavedOf(name), facts);
            if (!conditional)
                session.Step(() =>
                {
                    dynamic book = session.Open(Repo.File(name));
                    try
                    {
                        Sheets(book, name, facts);
                    }
                    finally
                    {
                        ExcelSession.Close(book);
                    }
                    return 0;
                });
        }
        catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
        {
            failure = (e.InnerException ?? e).Message;
            facts["error"] = failure;
            if (conditional)
                ended++;
            excel = Recover(excel);
        }
        Write(XlsTruth.AnswerOf(saved), facts);
        Console.WriteLine($"    {name}: {(failure == null ? "saved" : "failed: " + failure)}");
        return failure == null;
    }

    /// <summary>The first worksheets of an open workbook as Excel hands them out in the formats that hold one sheet.</summary>
    static void Sheets(dynamic book, string name, Dictionary<string, object?> facts)
    {
        var (count, taken) = ((int)book.Sheets.Count, 0);
        for (var i = 1; i <= count && taken < MostSheets; i++)
        {
            dynamic sheet = book.Sheets[i];
            try
            {
                if ((int)sheet.Type != -4167 || (int)sheet.Visible != -1)
                    continue;
                sheet.Activate();
            }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                continue;
            }
            taken++;
            for (var version = 2; version <= 4; version++)
            {
                try
                {
                    File.WriteAllBytes(SheetOf(name, i, version), Data((object)book, version == 2 ? "Biff" : "Biff" + version));
                }
                catch (Exception e) when (e is InvalidDataException or COMException { HResult: not (unchecked((int)0x800706BA) or unchecked((int)0x800706BE)) })
                {
                    facts[$"sheet {i} biff{version}"] = e.Message;
                }
            }
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern uint RegisterClipboardFormat(string name);

    [DllImport("kernel32.dll")]
    static extern IntPtr GlobalLock(IntPtr handle);

    [DllImport("kernel32.dll")]
    static extern bool GlobalUnlock(IntPtr handle);

    [DllImport("kernel32.dll")]
    static extern UIntPtr GlobalSize(IntPtr handle);

    [DllImport("ole32.dll")]
    static extern void ReleaseStgMedium(ref STGMEDIUM medium);

    /// <summary>What a workbook answers to a program that asks it for its data in a format, by the format's registered name.</summary>
    public static byte[] Data(object book, string name)
    {
        var format = new FORMATETC
        {
            cfFormat = (short)RegisterClipboardFormat(name), dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = TYMED.TYMED_HGLOBAL,
        };
        ((DataObject)book).GetData(ref format, out var medium);
        try
        {
            if (medium.tymed != TYMED.TYMED_HGLOBAL)
                throw new InvalidDataException($"{name}: handed out as {medium.tymed}");
            var bytes = new byte[(int)GlobalSize(medium.unionmember)];
            Marshal.Copy(GlobalLock(medium.unionmember), bytes, 0, bytes.Length);
            GlobalUnlock(medium.unionmember);
            return bytes;
        }
        finally
        {
            ReleaseStgMedium(ref medium);
        }
    }

    static ExcelSession? Recover(ExcelSession? excel)
    {
        if (excel == null || excel.Broken)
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

    static void Write(string path, Dictionary<string, object?> facts)
    {
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            foreach (var (key, value) in facts)
                json.WriteString(key, value?.ToString());
            json.WriteEndObject();
        }
        File.WriteAllBytes(path, buffer.ToArray());
    }
}
