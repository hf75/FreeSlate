using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Text.Json;
using System.Xml.Linq;
using XlsxCheck.Excel;
using DataObject = System.Runtime.InteropServices.ComTypes.IDataObject;

namespace XlsxCheck.Xls;

/// <summary>
/// What Excel makes of the formats before Excel 97: each chosen corpus workbook (see <see cref="XlsChoice"/>) Excel
/// saves as a workbook of Excel 5.0/95, then opens that file and saves it as .xlsx. The formats of Excel 2, 3 and 4 it
/// no longer saves, and it does not open them as it is set up; but its workbooks still hand out the sheet in front in
/// them, as data for other programs that link to cells (OLE's data interface, without the clipboard), and that is kept
/// for the first sheets of each workbook. The files land under artifacts/xlsx/formats/xls5 (not committed): NAME.xls, NAME.xls.xlsx and
/// NAME.1.biff2, .biff3, .biff4 for the first sheet, with a .json of what happened. Excel is taken for a batch of files
/// and given back between batches.
/// </summary>
[SupportedOSPlatform("windows")]
public static class OlderTruth
{
    // XlFileFormat
    const int Excel5 = 39, Excel8 = 56;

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

    /// <param name="filters">Parts of the names of the workbooks wanted; "sheets" first for the sheets in the formats of Excel 2, 3 and 4 alone.</param>
    /// <param name="redo">Whether workbooks answered before are asked again.</param>
    public static int Run(List<string> filters, bool redo)
    {
        var sheets = filters is ["sheets", ..];
        if (sheets)
            filters = filters[1..];
        var work = XlsChoice.Chosen().Where(n => filters.Count == 0 || filters.Any(f => n.Contains(f, StringComparison.OrdinalIgnoreCase)))
            .Where(n => redo || !File.Exists(sheets ? SheetAnswerOf(n) : XlsTruth.AnswerOf(SavedOf(n)))).ToList();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var (failed, next) = (0, 0);
        while (next < work.Count)
        {
            if (!InTurn(session =>
                {
                    var turn = System.Diagnostics.Stopwatch.StartNew();
                    while (next < work.Count && turn.Elapsed < Turn)
                    {
                        var name = work[next++];
                        if (!(sheets ? HandOut(ref session, name) : Save(ref session, name) & HandOut(ref session, name)))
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

    /// <summary>Has Excel open files made to ask it something and save each as .xlsx beside it.</summary>
    public static int Reopen(string folder, bool redo)
    {
        var work = Directory.EnumerateFiles(folder, "*.xls").Select(Path.GetFullPath).Where(f => f.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) && (redo || !File.Exists(f + ".xlsx"))).Order(StringComparer.Ordinal).ToList();
        var failed = 0;
        if (work.Count > 0 && !InTurn(session =>
            {
                foreach (var file in work)
                {
                    File.Delete(file + ".xlsx");
                    if (!Ask(ref session, Path.GetFileName(file), file + ".json", (excel, facts) => XlsTruth.Reopen(excel, file, file + ".xlsx", facts)))
                        failed++;
                }
                return session;
            }))
            return 1;
        Console.WriteLine($"older reopen: {work.Count - failed} of {work.Count} saved");
        return 0;
    }

    /// <summary>
    /// Has Excel open the packages the engine made of old files (the .xlsx files of a folder) and says which of them it
    /// repairs or refuses, and where it shows fewer shapes on a sheet than the package holds: a drawing it cannot read it
    /// leaves out without a word.
    /// </summary>
    public static int Opened(string folder)
    {
        var work = Directory.EnumerateFiles(folder, "*.xlsx").Select(Path.GetFullPath).Order(StringComparer.Ordinal).ToList();
        var (next, taken) = (0, 0);
        var others = new List<string>();
        while (next < work.Count)
        {
            if (!InTurn(session =>
                {
                    var turn = System.Diagnostics.Stopwatch.StartNew();
                    while (next < work.Count && turn.Elapsed < Turn)
                    {
                        var file = work[next++];
                        try
                        {
                            session ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
                            var problem = "";
                            var shapes = XlsDrawings.Shapes(file);
                            With(session, file, book =>
                            {
                                if (Excel.Edits.Repaired(book) != null)
                                    problem = "repaired";
                                foreach (dynamic sheet in ((dynamic)book).Worksheets)
                                {
                                    var (name, count) = ((string)sheet.Name, (int)sheet.Shapes.Count);
                                    if (!shapes.TryGetValue(name, out var held) || held == count)
                                        continue;
                                    problem += $" {name}: {count} shapes of {held}";
                                    // Excel sometimes counts more than it has.
                                    foreach (dynamic shape in sheet.Shapes)
                                        problem += $", {shape.Name}";
                                }
                            });
                            if (problem.Length == 0)
                                taken++;
                            else
                                others.Add($"{Path.GetFileName(file)}: {problem}");
                        }
                        catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or System.Reflection.TargetInvocationException)
                        {
                            others.Add($"{Path.GetFileName(file)}: {(e.InnerException ?? e).Message.ReplaceLineEndings(" ")}");
                            session = Recover(session);
                        }
                    }
                    return session;
                }))
                return 1;
            Console.WriteLine($"  {next} of {work.Count}");
        }
        foreach (var other in others)
            Console.WriteLine("    " + other);
        Console.WriteLine($"older opened: {taken} of {work.Count} as they are");
        return others.Count == 0 ? 0 : 1;
    }

    /// <summary>
    /// Has Excel save the .xlsx files of a folder as workbooks of Excel 97 to 2003 (NAME.8.xls) and of Excel 5.0 and 95
    /// (NAME.5.xls) beside them, and each of these as .xlsx again.
    /// </summary>
    public static int SaveAll(string folder, bool redo)
    {
        var work = Directory.EnumerateFiles(folder, "*.xlsx").Select(Path.GetFullPath).Where(f => !f.EndsWith(".xls.xlsx", StringComparison.OrdinalIgnoreCase)).Order(StringComparer.Ordinal)
            .SelectMany(f => new[] { (Book: f, Version: 8), (Book: f, Version: 5) }).Where(w => redo || !File.Exists(Path.ChangeExtension(w.Book, null) + $".{w.Version}.xls.json")).ToList();
        var (failed, next) = (0, 0);
        while (next < work.Count)
        {
            if (!InTurn(session =>
                {
                    var turn = System.Diagnostics.Stopwatch.StartNew();
                    while (next < work.Count && turn.Elapsed < Turn)
                    {
                        var (book, version) = work[next++];
                        var saved = Path.ChangeExtension(book, null) + $".{version}.xls";
                        if (!Ask(ref session, Path.GetFileName(saved), saved + ".json", (excel, facts) => SaveAs(excel, book, saved, version == 8 ? Excel8 : Excel5, facts)))
                            failed++;
                    }
                    return session;
                }))
                return 1;
            Console.WriteLine($"  {next} of {work.Count}");
        }
        Console.WriteLine($"older save: {work.Count - failed} of {work.Count} saved");
        return 0;
    }

    /// <summary>What happened when Excel was asked for a workbook's sheets.</summary>
    static string SheetAnswerOf(string name) => SavedOf(name) + ".sheets.json";

    /// <summary>
    /// A copy of a workbook without its conditional formats: Excel 16.0.20625 ends when it writes a sheet that has some in
    /// the formats of Excel 2, 3 and 4 (measured).
    /// </summary>
    static string Plain(string path)
    {
        var copy = Path.Combine(Folder, "plain" + Path.GetExtension(path));
        File.Copy(path, copy, true);
        using var zip = System.IO.Compression.ZipFile.Open(copy, System.IO.Compression.ZipArchiveMode.Update);
        foreach (var entry in zip.Entries.Where(e => e.FullName.Contains("worksheets/", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            using var stream = entry.Open();
            var xml = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
            var formats = xml.Descendants().Where(e => e.Name.LocalName is "conditionalFormatting" or "conditionalFormattings").ToList();
            if (formats.Count == 0)
                continue;
            formats.ForEach(e => e.Remove());
            stream.SetLength(0);
            xml.Save(stream, SaveOptions.DisableFormatting);
        }
        return copy;
    }

    /// <summary>Has Excel for the time of some work: waits for one of the machine's turns, gives it back afterwards.</summary>
    public static bool InTurn(Func<ExcelSession?, ExcelSession?> work)
    {
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(45)))
        {
            Console.Error.WriteLine("older: other runs have held Excel for 45 minutes; try again.");
            return false;
        }
        try
        {
            work(null)?.Dispose();
            return true;
        }
        finally
        {
            turn.Release();
        }
    }

    /// <summary>Has Excel save a workbook for Excel 5.0 and 95 and that file as .xlsx.</summary>
    static bool Save(ref ExcelSession? excel, string name)
    {
        var saved = SavedOf(name);
        return Ask(ref excel, name, XlsTruth.AnswerOf(saved), (session, facts) => SaveAs(session, Repo.File(name), saved, Excel5, facts));
    }

    /// <summary>Has Excel save a workbook in one of the older formats and that file as .xlsx beside it.</summary>
    static void SaveAs(ExcelSession session, string path, string saved, int format, Dictionary<string, object?> facts)
    {
        File.Delete(saved);
        File.Delete(saved + ".xlsx");
        With(session, path, book =>
        {
            try { ((dynamic)book).CheckCompatibility = false; } catch (COMException) { }
            ExcelSession.Call(book, "SaveAs", [("Filename", Path.GetFullPath(saved)), ("FileFormat", format)]);
        });
        XlsTruth.Reopen(session, saved, saved + ".xlsx", facts);
    }

    /// <summary>Has Excel hand out the first sheets of a workbook in the formats that hold one sheet.</summary>
    static bool HandOut(ref ExcelSession? excel, string name) =>
        Ask(ref excel, name, SheetAnswerOf(name), (session, facts) => With(session, Plain(Repo.File(name)), book => Sheets(book, name, facts)));

    /// <summary>Opens a workbook in Excel for some work.</summary>
    static void With(ExcelSession session, string path, Action<object> work) => session.Step(() =>
    {
        dynamic book = session.Open(path);
        try
        {
            work(book);
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return 0;
    });

    /// <summary>Asks Excel something about a workbook and writes down what happened.</summary>
    static bool Ask(ref ExcelSession? excel, string name, string answer, Action<ExcelSession, Dictionary<string, object?>> work)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(answer)!);
        var facts = new Dictionary<string, object?>();
        string? failure = null;
        try
        {
            excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
            facts["excel"] = excel.Version;
            work(excel, facts);
        }
        catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException
                                      or System.Reflection.TargetInvocationException or System.Xml.XmlException or InvalidDataException)
        {
            facts["error"] = failure = (e.InnerException ?? e).Message;
            excel = Recover(excel);
        }
        Write(answer, facts);
        Console.WriteLine($"    {name}: {(failure == null ? "done" : "failed: " + failure)}");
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
            object whole;
            try
            {
                whole = Cells(book, sheet);
            }
            catch (Exception e) when (e is COMException or InvalidCastException)
            {
                facts[$"sheet {i}"] = e.Message;
                whole = book;
            }
            for (var version = 2; version <= 4; version++)
            {
                try
                {
                    File.WriteAllBytes(SheetOf(name, i, version), Data(whole, version == 2 ? "Biff" : "Biff" + version));
                }
                catch (Exception e) when (e is InvalidDataException or COMException { HResult: not (unchecked((int)0x800706BA) or unchecked((int)0x800706BE)) })
                {
                    facts[$"sheet {i} biff{version}"] = e.Message;
                }
            }
        }
    }

    /// <summary>
    /// The cells of a sheet as an object that hands out data, by the way links to cells find them: the workbook itself
    /// hands out the ten rows and seven columns only that it shows as an object.
    /// </summary>
    static object Cells(dynamic book, dynamic sheet)
    {
        dynamic used = sheet.UsedRange;
        var (rows, columns) = (Math.Min(16384, (int)used.Row + (int)used.Rows.Count - 1), Math.Min(256, (int)used.Column + (int)used.Columns.Count - 1));
        // The item is written in the letters of Excel's language: Z1S1 in German.
        var (row, column) = ((string)book.Application.International(6), (string)book.Application.International(7));
        var item = $"{(string)sheet.Name}!{row}1{column}1:{row}{rows}{column}{columns}";
        Marshal.ThrowExceptionForHR(CreateBindCtx(0, out var context));
        var wanted = typeof(DataObject).GUID;
        ((IOleItemContainer)(object)book).GetObject(item, 0, context, ref wanted, out var found);
        return found;
    }

    [DllImport("ole32.dll")]
    static extern int CreateBindCtx(uint reserved, out IBindCtx context);

    /// <summary>What finds a part of a document by its name (OLE's IOleItemContainer).</summary>
    [ComImport, Guid("0000011C-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleItemContainer
    {
        void ParseDisplayName(IBindCtx context, [MarshalAs(UnmanagedType.LPWStr)] string name, out uint eaten, out IMoniker moniker);
        void EnumObjects(uint flags, out IntPtr enumerator);
        void LockContainer([MarshalAs(UnmanagedType.Bool)] bool locked);
        void GetObject([MarshalAs(UnmanagedType.LPWStr)] string item, uint speed, IBindCtx context, ref Guid type, [MarshalAs(UnmanagedType.IUnknown)] out object found);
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
