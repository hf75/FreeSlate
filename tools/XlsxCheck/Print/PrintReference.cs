using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using XlsxCheck.Excel;

namespace XlsxCheck.Print;

/// <summary>
/// Excel's printed pages of workbooks, the reference of the check `print`: a hidden Excel of its own opens each workbook
/// as it was saved (read-only, no macros, no links updated, no calculation; see <see cref="ExcelSession"/>) and exports
/// it to PDF as Excel prints it (Workbook.ExportAsFixedFormat: every sheet that prints, print areas honored, the
/// document's properties left out). It lays the pages out with the metrics of the default printer, which the reference
/// notes. One Excel at a time answers, however many runs and oracles there are: they take turns through the oracle's
/// mutex.
/// </summary>
[SupportedOSPlatform("windows")]
public static partial class PrintReference
{
    /// <summary>The folder a workbook's reference lies in: Excel's PDF and what is noted about it.</summary>
    public static string Folder(string name) => Path.Combine(Repo.ArtifactsOf(name), "print");

    public static string PdfOf(string name) => Path.Combine(Folder(name), "excel.pdf");

    public static string InfoOf(string name) => Path.Combine(Folder(name), "excel.json");

    /// <summary>What a reference says: the workbook's hash, Excel's version and printer, and whether Excel printed anything.</summary>
    public sealed record Info(string Hash, string Excel, string Printer, string Result, string? Problem, string Made);

    public static Info? Load(string name)
    {
        var file = InfoOf(name);
        return File.Exists(file) ? JsonSerializer.Deserialize<Info>(File.ReadAllText(file)) : null;
    }

    public static string Hash(string file) => Convert.ToHexStringLower(SHA256.HashData(File.ReadAllBytes(file)));

    /// <summary>Names of files made to break their readers: those stay away from Excel (as in Truth).</summary>
    [GeneratedRegex("fuzz|crash|cve-|poc[-_]|bomb|xxe|forcepoint|^sec[0-9]|exploit", RegexOptions.IgnoreCase)]
    private static partial Regex Hostile();

    /// <summary>Whether a workbook is one Excel is not to open: macro-enabled, or made to break its readers.</summary>
    public static string? Skipped(string name) =>
        Path.GetExtension(name).ToLowerInvariant() is ".xlsm" or ".xltm" ? "macro-enabled"
        : Hostile().IsMatch(Path.GetFileName(name)) ? "a fuzzing or exploit test file"
        : null;

    // XlFixedFormatType, XlFixedFormatQuality
    const int TypePdf = 0, QualityStandard = 0;

    public static int Run(List<string> names, bool redo)
    {
        var work = new List<string>();
        var (there, skipped) = (0, 0);
        foreach (var name in names)
        {
            if (Skipped(name) != null)
            {
                skipped++;
                continue;
            }
            if (!redo && Load(name) is { } info && info.Hash == Hash(Repo.File(name)))
            {
                there++;
                continue;
            }
            work.Add(name);
        }
        if (work.Count == 0)
        {
            Console.WriteLine($"print-reference: {there} made before, {skipped} skipped, nothing to do");
            return 0;
        }
        // Runs of several working trees ask in turn.
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
        {
            Console.Error.WriteLine("print-reference: another run has held Excel for 20 minutes; try again.");
            return 1;
        }
        var (made, empty, failed) = (0, 0, 0);
        try
        {
            ExcelSession? excel = null;
            try
            {
                foreach (var name in work)
                {
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromSeconds(180) };
                    var session = excel;
                    var folder = Folder(name);
                    Directory.CreateDirectory(folder);
                    var pdf = PdfOf(name);
                    if (File.Exists(pdf))
                        File.Delete(pdf);
                    var hash = Hash(Repo.File(name));
                    string result, printer = "";
                    string? problem = null;
                    try
                    {
                        printer = session.Step(() => Export(session, Repo.File(name), Repo.Password(name), pdf));
                        result = File.Exists(pdf) ? "pages" : "nothing";
                    }
                    catch (Exception e) when (e is not OutOfMemoryException)
                    {
                        // Excel says "nothing to print" by failing the export: a workbook without content.
                        (result, problem) = session.Broken ? ("failed", "over the time limit") : e is COMException { HResult: unchecked((int)0x800A03EC) } ? ("nothing", e.Message) : ("failed", e.Message);
                        if (session.Broken)
                            excel = null;
                        else
                        {
                            try { session.CloseAll(); }
                            catch (Exception) { session.Dispose(); excel = null; }
                        }
                    }
                    var info = new Info(hash, session.Version, printer, result, problem, DateTime.Now.ToString("yyyy-MM-dd'T'HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture));
                    File.WriteAllText(InfoOf(name), JsonSerializer.Serialize(info, new JsonSerializerOptions { WriteIndented = true }));
                    switch (result)
                    {
                        case "pages": made++; break;
                        case "nothing": empty++; break;
                        default: failed++; break;
                    }
                    Console.WriteLine($"  {result,-8} {name}{(problem != null ? $" ({problem.Split('\n')[0].Trim()})" : "")}");
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        finally
        {
            turn.Release();
        }
        Console.WriteLine($"print-reference: {made} printed, {empty} with nothing to print, {failed} failed, {there} made before, {skipped} skipped");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>The file of what Excel says about each sheet's layout (see <see cref="Layout"/>).</summary>
    public static string LayoutOf(string name) => Path.Combine(Folder(name), "layout.json");

    /// <summary>Exports a workbook to PDF as Excel prints it; returns the printer Excel laid it out for.</summary>
    static string Export(ExcelSession excel, string path, string? password, string pdf)
    {
        dynamic app = excel.Application;
        dynamic book = excel.Open(path, password);
        try
        {
            var printer = "";
            try { printer = Convert.ToString(app.ActivePrinter, System.Globalization.CultureInfo.InvariantCulture) ?? ""; }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            var layout = Path.Combine(Path.GetDirectoryName(pdf)!, "layout.json");
            if (File.Exists(layout))
                File.Delete(layout);
            // Formulas over entities and pictures print as #VALUE! and struck out until Excel has calculated them itself.
            if (Path.GetFileName(path) is { } name && (name.StartsWith("v-", StringComparison.Ordinal) || name.StartsWith("w-", StringComparison.Ordinal)))
                app.Calculate();
            try
            {
                book.ExportAsFixedFormat(Type: TypePdf, Filename: Path.GetFullPath(pdf), Quality: QualityStandard, IncludeDocProperties: false,
                    IgnorePrintAreas: false, OpenAfterPublish: false);
            }
            finally
            {
                // What the sheets say about their layout, also where nothing printed.
                try { File.WriteAllText(layout, Layout(book)); }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException && !ExcelSession.IsBusy(e))
                {
                    File.WriteAllText(layout, JsonSerializer.Serialize(new { error = e.Message }));
                }
            }
            return printer;
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    /// <summary>Rows and columns read at most for a sheet's layout.</summary>
    const int MaxRows = 3000, MaxColumns = 400;

    /// <summary>
    /// What Excel says about the layout of each worksheet once it has printed it, as JSON: its used range, the screen's
    /// row heights and column widths in points over it (and a little beyond), the standard height and width, the page
    /// setup as Excel took it, and the page breaks it made (automatic and manual), counted from one.
    /// </summary>
    static string Layout(dynamic book)
    {
        var invariant = System.Globalization.CultureInfo.InvariantCulture;
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Indented = false }))
        {
            json.WriteStartArray();
            foreach (dynamic sheet in book.Worksheets)
            {
                json.WriteStartObject();
                json.WriteString("name", (string)sheet.Name);
                json.WriteNumber("visible", Convert.ToInt32(sheet.Visible, invariant));
                dynamic used = sheet.UsedRange;
                int row = (int)used.Row, column = (int)used.Column, rows = (int)used.Rows.Count, columns = (int)used.Columns.Count;
                json.WriteString("used", (string)used.Address(false, false));
                json.WriteNumber("standardHeight", Convert.ToDouble(sheet.StandardHeight, invariant));
                json.WriteNumber("standardWidth", Convert.ToDouble(sheet.StandardWidth, invariant));
                Try(json, "setup", () =>
                {
                    dynamic setup = sheet.PageSetup;
                    var text = new System.Text.StringBuilder();
                    void Add(string key, Func<object?> value)
                    {
                        try { text.Append(key).Append('=').Append(Convert.ToString(value(), invariant)).Append(';'); }
                        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { text.Append(key).Append("=?;"); }
                    }
                    Add("paper", () => setup.PaperSize);
                    Add("orientation", () => setup.Orientation);
                    Add("zoom", () => setup.Zoom);
                    Add("wide", () => setup.FitToPagesWide);
                    Add("tall", () => setup.FitToPagesTall);
                    Add("left", () => setup.LeftMargin);
                    Add("right", () => setup.RightMargin);
                    Add("top", () => setup.TopMargin);
                    Add("bottom", () => setup.BottomMargin);
                    Add("header", () => setup.HeaderMargin);
                    Add("footer", () => setup.FooterMargin);
                    Add("area", () => setup.PrintArea);
                    Add("titleRows", () => setup.PrintTitleRows);
                    Add("titleColumns", () => setup.PrintTitleColumns);
                    Add("pages", () => setup.Pages.Count);
                    return text.ToString();
                });
                var lastRow = Math.Min(row + rows + 4, MaxRows);
                var lastColumn = Math.Min(column + columns + 4, MaxColumns);
                json.WriteStartArray("heights");
                for (var r = 1; r <= lastRow; r++)
                    json.WriteNumberValue(Convert.ToDouble(sheet.Rows[r].RowHeight, invariant));
                json.WriteEndArray();
                json.WriteStartArray("widths");
                for (var c = 1; c <= lastColumn; c++)
                    json.WriteNumberValue(Convert.ToDouble(sheet.Columns[c].Width, invariant));
                json.WriteEndArray();
                Breaks(json, "rowBreaks", () => sheet.HPageBreaks, b => (int)b.Location.Row);
                Breaks(json, "columnBreaks", () => sheet.VPageBreaks, b => (int)b.Location.Column);
                json.WriteEndObject();
            }
            json.WriteEndArray();
        }
        return System.Text.Encoding.UTF8.GetString(buffer.ToArray());

        static void Try(Utf8JsonWriter json, string key, Func<string> value)
        {
            try { json.WriteString(key, value()); }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { json.WriteString(key, "?"); }
        }

        // A break as its first row or column and whether it is a manual one ("12m") or automatic ("12").
        static void Breaks(Utf8JsonWriter json, string key, Func<dynamic> breaks, Func<dynamic, int> place)
        {
            json.WriteStartArray(key);
            try
            {
                dynamic all = breaks();
                var count = (int)all.Count;
                for (var i = 1; i <= count; i++)
                {
                    try
                    {
                        dynamic b = all.Item(i);
                        json.WriteStringValue(place(b) + ((int)b.Type == -4135 ? "m" : ""));
                    }
                    catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException) { json.WriteStringValue("?"); }
                }
            }
            catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException) { }
            json.WriteEndArray();
        }
    }
}
