using System.IO.Compression;
using System.Runtime.Versioning;
using System.Text.Json;

namespace XlsxCheck.Excel;

/// <summary>
/// What Excel says about a workbook, written once per workbook as truth.json.gz for the checks that run without Excel:
/// its sheets in order with their kind and visibility; every cell of each worksheet's used range that holds something,
/// with its value as stored (Value2, read in manual mode before anything is calculated), its formula as Excel shows it
/// (Formula2, and Formula where that reads otherwise) and the text it displays (Text); the defined names; and the
/// values a full calculation changes. A cell is [row, column, value, formula, text, older formula], counted from one.
/// </summary>
[SupportedOSPlatform("windows")]
public static partial class Truth
{
    /// <summary>Used ranges beyond this many cells are not read (formatted to the sheet's edge), texts beyond this many per workbook not asked for.</summary>
    const long MaxCells = 4_000_000;
    const int MaxTexts = 20_000, MaxChanges = 100_000;

    /// <summary>The file Excel's answers for a workbook are kept in.</summary>
    public static string FileOf(string name) => Path.Combine(Repo.ArtifactsOf(name), "truth.json.gz");

    public static int Run(List<string> names, bool redo)
    {
        var (read, failed, skipped) = (0, 0, 0);
        ExcelSession? excel = null;
        var clock = System.Diagnostics.Stopwatch.StartNew();
        try
        {
            foreach (var name in names)
            {
                var target = FileOf(name);
                if (!redo && File.Exists(target))
                {
                    skipped++;
                    continue;
                }
                byte[] json;
                if (Path.GetExtension(name).ToLowerInvariant() is ".xlsm" or ".xltm")
                    json = Note("skipped", "macro-enabled: not opened in Excel");
                else if (Hostile().IsMatch(Path.GetFileName(name)))
                    json = Note("skipped", "a fuzzing or exploit test file: not opened in Excel");
                else
                {
                    excel ??= new ExcelSession();
                    var session = excel;
                    try
                    {
                        json = session.Step(() => Patient(session, () => Dump(session, Repo.File(name), Repo.Password(name))));
                        read++;
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        json = Note("error", e.Message);
                        failed++;
                        if (session.Broken)
                        {
                            excel = null;
                            Console.WriteLine($"  over the limit, Excel ended: {name}");
                        }
                        else
                        {
                            try { session.CloseAll(); }
                            catch (Exception) { session.Dispose(); excel = null; }
                        }
                    }
                }
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                using var file = File.Create(target);
                using var zip = new GZipStream(file, CompressionLevel.Optimal);
                zip.Write(json);
                if ((read + failed) % 100 == 0 && read + failed > 0)
                    Console.WriteLine($"  {read + failed} workbooks, {clock.Elapsed.TotalSeconds:F0} s");
            }
        }
        finally
        {
            excel?.Dispose();
        }
        Console.WriteLine($"truth: {read} read, {failed} not opened or failed, {skipped} there already, {clock.Elapsed.TotalSeconds:F0} s");
        return 0;
    }

    /// <summary>Names of files made to break their readers: those stay away from Excel.</summary>
    [System.Text.RegularExpressions.GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit", System.Text.RegularExpressions.RegexOptions.IgnoreCase)]
    private static partial System.Text.RegularExpressions.Regex Hostile();

    static byte[] Note(string key, string text)
    {
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer))
        {
            json.WriteStartObject();
            json.WriteString(key, text);
            json.WriteEndObject();
        }
        return buffer.ToArray();
    }

    /// <summary>Does a piece of work again where Excel was busy and turned a call away.</summary>
    static T Patient<T>(ExcelSession excel, Func<T> work)
    {
        for (var tries = 0; ; tries++)
        {
            try
            {
                return work();
            }
            catch (Exception e) when (tries < 4 && ExcelSession.IsBusy(e))
            {
                Thread.Sleep(1000);
                excel.WaitReady();
                try { excel.CloseAll(); }
                catch (Exception again) when (ExcelSession.IsBusy(again)) { Thread.Sleep(2000); }
            }
        }
    }

    /// <summary>Excel says only what a file holds and calculates nothing: for formulas that would ask somebody else, as Python in cells does.</summary>
    public static bool Still;

    static byte[] Dump(ExcelSession excel, string path, string? password = null)
    {
        dynamic book = excel.Open(path, password);
        try
        {
            using var buffer = new MemoryStream();
            using (var json = new Utf8JsonWriter(buffer))
            {
                json.WriteStartObject();
                json.WriteString("excel", excel.Version);
                json.WriteBoolean("date1904", (bool)book.Date1904);
                // A file Excel had to repair says so in its window's caption.
                try { json.WriteString("caption", (string)book.Windows[1].Caption); }
                catch (Exception e) when (e is System.Runtime.InteropServices.COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }

                var kinds = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (dynamic sheet in book.Worksheets) kinds[(string)sheet.Name] = "worksheet";
                foreach (dynamic sheet in book.Charts) kinds[(string)sheet.Name] = "chart";
                foreach (dynamic sheet in book.Excel4MacroSheets) kinds[(string)sheet.Name] = "macro";
                foreach (dynamic sheet in book.DialogSheets) kinds[(string)sheet.Name] = "dialog";

                var texts = 0;
                Trace("sheets");
                var ranges = new List<(dynamic Sheet, int Row, int Column, int Rows, int Columns, Array? Values)>();
                json.WriteStartArray("sheets");
                foreach (dynamic sheet in book.Sheets)
                {
                    var name = (string)sheet.Name;
                    var kind = kinds.GetValueOrDefault(name, "other");
                    json.WriteStartObject();
                    json.WriteString("name", name);
                    json.WriteString("kind", kind);
                    json.WriteNumber("visible", (int)sheet.Visible);
                    if (kind == "worksheet")
                    {
                        dynamic used = sheet.UsedRange;
                        int row = (int)used.Row, column = (int)used.Column, rows = (int)used.Rows.Count, columns = (int)used.Columns.Count;
                        json.WriteString("used", (string)used.Address(false, false));
                        if ((long)rows * columns > MaxCells)
                        {
                            json.WriteBoolean("tooLarge", true);
                            ranges.Add((sheet, row, column, 0, 0, null));
                        }
                        else
                        {
                            var values = Grid(used.Value2);
                            // A protected sheet that hides its formulas gives none; then the answers say so.
                            Array legacy, formulas;
                            try { legacy = Grid(Still ? used.FormulaLocal : used.Formula); }
                            catch (System.Runtime.InteropServices.COMException e) when (!ExcelSession.IsBusy(e))
                            {
                                legacy = Array.CreateInstance(typeof(object), [rows, columns], [1, 1]);
                                json.WriteBoolean("formulasHidden", true);
                            }
                            try { formulas = Grid(used.Formula2); }
                            catch (System.Runtime.InteropServices.COMException e) when (!ExcelSession.IsBusy(e)) { formulas = legacy; }
                            ranges.Add((sheet, row, column, rows, columns, values));
                            json.WriteStartArray("cells");
                            for (var i = 0; i < rows; i++)
                            {
                                for (var j = 0; j < columns; j++)
                                {
                                    var value = values.GetValue(i + 1, j + 1);
                                    var formula = formulas.GetValue(i + 1, j + 1) as string;
                                    var isFormula = formula is { Length: > 1 } && formula[0] == '=' && !(value is string same && same == formula);
                                    if (value == null && !isFormula)
                                        continue;
                                    json.WriteStartArray();
                                    json.WriteNumberValue(row + i);
                                    json.WriteNumberValue(column + j);
                                    Write(json, value);
                                    if (isFormula) json.WriteStringValue(formula); else json.WriteNullValue();
                                    if (texts < MaxTexts)
                                    {
                                        texts++;
                                        json.WriteStringValue((string)sheet.Cells[row + i, column + j].Text);
                                    }
                                    else
                                        json.WriteNullValue();
                                    // The formula as Excel wrote it before dynamic arrays, where it reads otherwise.
                                    if (isFormula && legacy.GetValue(i + 1, j + 1) is string old && old != formula)
                                        json.WriteStringValue(old);
                                    json.WriteEndArray();
                                }
                            }
                            json.WriteEndArray();
                        }
                    }
                    json.WriteEndObject();
                }
                json.WriteEndArray();
                if (texts >= MaxTexts)
                    json.WriteBoolean("textsTruncated", true);

                Trace("names");
                json.WriteStartArray("names");
                foreach (dynamic name in book.Names)
                {
                    json.WriteStartObject();
                    json.WriteString("name", (string)name.Name);
                    try { json.WriteString("refersTo", (string)name.RefersTo); }
                    catch (Exception e) when (e is System.Runtime.InteropServices.COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { json.WriteNull("refersTo"); }
                    json.WriteBoolean("visible", (bool)name.Visible);
                    json.WriteEndObject();
                }
                json.WriteEndArray();

                // What calculating everything anew changes: the values of today's Excel where they are not the stored ones.
                if (!Still)
                {
                    Trace("calculate");
                    excel.Application.CalculateFull();
                    excel.WaitReady();
                }
                var changes = 0;
                json.WriteStartArray("recalculated");
                for (var s = 0; s < ranges.Count && changes < MaxChanges; s++)
                {
                    var (sheet, row, column, rows, columns, before) = ranges[s];
                    if (before == null)
                        continue;
                    dynamic range = sheet.Range[sheet.Cells[row, column], sheet.Cells[row + rows - 1, column + columns - 1]];
                    var after = Grid(range.Value2);
                    for (var i = 1; i <= rows && changes < MaxChanges; i++)
                    {
                        for (var j = 1; j <= columns && changes < MaxChanges; j++)
                        {
                            var (old, now) = (before.GetValue(i, j), after.GetValue(i, j));
                            if (Equals(old, now))
                                continue;
                            changes++;
                            json.WriteStartArray();
                            json.WriteNumberValue(s);
                            json.WriteNumberValue(row + i - 1);
                            json.WriteNumberValue(column + j - 1);
                            Write(json, now);
                            json.WriteEndArray();
                        }
                    }
                }
                json.WriteEndArray();
                if (changes >= MaxChanges)
                    json.WriteBoolean("recalculatedTruncated", true);
                json.WriteEndObject();
            }
            return buffer.ToArray();
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    /// <summary>Says where the work stands when asked to (XLSXCHECK_TRACE): which step a failure belongs to.</summary>
    static void Trace(string step)
    {
        if (Environment.GetEnvironmentVariable("XLSXCHECK_TRACE") != null)
            Console.Error.WriteLine($"   .. {step}");
    }

    /// <summary>A range's values as a grid counted from one: Excel gives a single cell's value as it is.</summary>
    static Array Grid(object? values)
    {
        if (values is Array grid)
            return grid;
        var single = Array.CreateInstance(typeof(object), [1, 1], [1, 1]);
        single.SetValue(values, 1, 1);
        return single;
    }

    /// <summary>A cell value: a number, a text, a logical value, null for an empty cell, an error as {"e": code} (2007 is #DIV/0!).</summary>
    static void Write(Utf8JsonWriter json, object? value)
    {
        switch (value)
        {
            case null: json.WriteNullValue(); break;
            case double number: json.WriteNumberValue(number); break;
            case string text: json.WriteStringValue(text); break;
            case bool logical: json.WriteBooleanValue(logical); break;
            // An error comes as the HRESULT of its code: 0x800A0000 + code.
            case int error:
                json.WriteStartObject();
                json.WriteNumber("e", error - unchecked((int)0x800A0000));
                json.WriteEndObject();
                break;
            default: json.WriteStringValue(Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)); break;
        }
    }
}
