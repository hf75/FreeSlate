using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel how it opens and saves comma-separated files. Each file of tests/corpus/xlsx/csv is opened twice, as
/// Excel opens it from code (English notation, values separated by commas) and as it opens a file from the Explorer
/// (the notation of the user's language: here German, with semicolons); for each, what the cells then hold and the
/// bytes Excel writes saving the sheet as CSV and as CSV UTF-8. The workbooks of <see cref="CsvBooks"/> are saved
/// as CSV the same two ways. The answers go beside the files: name.json for name.csv, book-name.json for a workbook.
/// </summary>
public static class CsvTruth
{
    // XlFileFormat
    const int Csv = 6, CsvUtf8 = 62, Text = -4158, UnicodeText = 42;

    /// <summary>The kinds of text file a sheet is saved as: CSV, CSV UTF-8, Text (Tab delimited) and Unicode Text.</summary>
    public static readonly (string Key, int Format, string Extension)[] Saves =
        [("csv", Csv, ".csv"), ("utf8", CsvUtf8, ".csv"), ("txt", Text, ".txt"), ("unicode", UnicodeText, ".txt")];

    /// <summary>The ways of opening and saving: English notation, and the user's (Local).</summary>
    public static readonly string[] Modes = ["en", "local"];

    [SupportedOSPlatform("windows")]
    public static int Run(bool redo)
    {
        var folder = Path.Combine(Repo.Corpus, "csv");
        // CSV files, and text files (.txt), which Excel opens with tabs between values.
        var inputs = Directory.GetFiles(folder).Where(f => Path.GetExtension(f) is ".csv" or ".txt" or ".tsv" or ".prn" or ".dat").Order(StringComparer.Ordinal)
            .Where(f => redo || !File.Exists(Path.ChangeExtension(f, ".json"))).ToList();
        var books = CsvBooks.All.Where(b => redo || !File.Exists(Path.Combine(folder, $"book-{b.Name}.json"))).ToList();
        if (inputs.Count == 0 && books.Count == 0)
        {
            Console.Error.WriteLine("csvtruth: every file answered before, nothing to ask");
            return 0;
        }
        var temp = Path.Combine(Path.GetTempPath(), "FreeSlate-csv-" + Environment.ProcessId);
        Directory.CreateDirectory(temp);
        using var turn = new Mutex(false, "Local\\FreeSlate-XlsxCheck-Excel");
        try
        {
            if (!turn.WaitOne(TimeSpan.FromMinutes(20)))
            {
                Console.Error.WriteLine("csvtruth: another run has held Excel for 20 minutes; try again.");
                return 1;
            }
        }
        catch (AbandonedMutexException)
        {
        }
        try
        {
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromMinutes(5) };
            foreach (var input in inputs)
            {
                var name = Path.GetFileName(input);
                try
                {
                    var answer = Answer(excel, (mode, place) =>
                    {
                        var copy = Path.Combine(place, name);
                        File.Copy(input, copy, overwrite: true);
                        return copy;
                    }, temp, cells: true);
                    File.WriteAllText(Path.ChangeExtension(input, ".json"), answer, new UTF8Encoding(false));
                    Console.Error.WriteLine($"csvtruth: {name}");
                }
                catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                    Console.Error.WriteLine($"csvtruth: {name} failed: {e.Message}");
                    excel.CloseAll();
                }
                if (excel.Broken)
                    return 1;
            }
            foreach (var (bookName, make) in books)
            {
                try
                {
                    var answer = Answer(excel, (mode, place) =>
                    {
                        var path = Path.Combine(place, bookName + ".xlsx");
                        make().Save(path);
                        return path;
                    }, temp, cells: false);
                    File.WriteAllText(Path.Combine(folder, $"book-{bookName}.json"), answer, new UTF8Encoding(false));
                    Console.Error.WriteLine($"csvtruth: book {bookName}");
                }
                catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                    Console.Error.WriteLine($"csvtruth: book {bookName} failed: {e.Message}");
                    excel.CloseAll();
                }
                if (excel.Broken)
                    return 1;
            }
        }
        finally
        {
            turn.ReleaseMutex();
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        return 0;
    }

    /// <summary>Opens a file the two ways and writes what Excel makes of it: the cells (for a CSV file) and the CSV it saves.</summary>
    [SupportedOSPlatform("windows")]
    static string Answer(ExcelSession excel, Func<string, string, string> place, string temp, bool cells)
    {
        var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping, Indented = true }))
        {
            json.WriteStartObject();
            json.WriteString("excel", excel.Version);
            // The day of the answers, what TODAY() gives and the year of a date written without one.
            json.WriteString("date", DateTime.Now.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture));
            foreach (var mode in Modes)
            {
                var local = mode == "local";
                var folder = Path.Combine(temp, mode);
                Directory.CreateDirectory(folder);
                var path = place(mode, folder);
                json.WriteStartObject(mode);
                excel.Step(() =>
                {
                    var book = excel.OpenInEnglish(path, local);
                    try
                    {
                        dynamic sheet = ((dynamic)book).Worksheets[1];
                        json.WriteString("sheet", (string)sheet.Name);
                        if (cells)
                            Cells(json, sheet);
                        foreach (var (key, format, extension) in Saves)
                            ExcelSession.Call(book, "SaveAs", [("Filename", Path.Combine(folder, $"saved-{key}{extension}")), ("FileFormat", format), ("Local", local)]);
                        // How the formulas read are kept in a workbook: of which kind, with what at signs.
                        if (cells)
                            ExcelSession.Call(book, "SaveAs", [("Filename", Path.Combine(folder, "saved.xlsx")), ("FileFormat", 51)]);
                    }
                    finally
                    {
                        ExcelSession.Close(book);
                    }
                    return 0;
                });
                // Read once Excel has let go of the files.
                foreach (var (key, _, extension) in Saves)
                    json.WriteString(key, Bytes(File.ReadAllBytes(Path.Combine(folder, $"saved-{key}{extension}"))));
                if (cells && Formulas(Path.Combine(folder, "saved.xlsx")) is { Count: > 0 } formulas)
                {
                    json.WriteStartArray("xlsx");
                    foreach (var formula in formulas)
                        json.WriteStringValue(formula);
                    json.WriteEndArray();
                }
                json.WriteEndObject();
            }
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray()) + "\n";
    }

    /// <summary>The formulas of a saved workbook's first sheet as its file has them: the cell, its attributes and the formula's.</summary>
    static List<string> Formulas(string path)
    {
        using var file = File.OpenRead(path);
        return Formulas(file);
    }

    /// <summary>The formulas of a workbook's first sheet as the answers keep them: "A1 [the cell's attributes] &lt;f its attributes&gt;text".</summary>
    public static List<string> Formulas(Stream workbook)
    {
        using var zip = new System.IO.Compression.ZipArchive(workbook, System.IO.Compression.ZipArchiveMode.Read);
        using var stream = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var sheet = System.Xml.Linq.XDocument.Load(stream);
        System.Xml.Linq.XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var formulas = new List<string>();
        foreach (var cell in sheet.Descendants(main + "c"))
        {
            if (cell.Element(main + "f") is not { } formula)
                continue;
            var own = string.Join(" ", cell.Attributes().Where(a => a.Name.LocalName is not ("r" or "s")).Select(a => $"{a.Name.LocalName}={a.Value}"));
            var its = string.Join(" ", formula.Attributes().Select(a => $"{a.Name.LocalName}={a.Value}"));
            formulas.Add($"{(string?)cell.Attribute("r")} [{own}] <f {its}>{formula.Value}");
        }
        return formulas;
    }

    /// <summary>The used cells: where, what kind (n, s, b, e, f), the value or formula, the number format and the prefix where there is one.</summary>
    [SupportedOSPlatform("windows")]
    static void Cells(Utf8JsonWriter json, dynamic sheet)
    {
        dynamic used = sheet.UsedRange;
        json.WriteString("used", (string)used.Address(false, false));
        int top = used.Row, left = used.Column, rows = used.Rows.Count, columns = used.Columns.Count;
        json.WriteStartArray("cells");
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                dynamic cell = sheet.Cells[top + r, left + c];
                var formula = (bool)cell.HasFormula;
                object? value = cell.Value2;
                if (!formula && value == null)
                    continue;
                json.WriteStartObject();
                json.WriteString("at", new FreeSlate.Xlsx.CellRef(top + r - 1, left + c - 1).ToString());
                var (kind, text) = Held(value);
                if (formula)
                {
                    json.WriteString("f", Compact((string)cell.Formula2));
                    json.WriteString("k", kind);
                    json.WriteString("v", Compact(text));
                }
                else
                {
                    json.WriteString("k", kind);
                    json.WriteString("v", Compact(text));
                }
                var format = (string)ExcelSession.Get((object)cell, "NumberFormat")!;
                if (format != "General")
                    json.WriteString("nf", format);
                var prefix = (string)cell.PrefixCharacter;
                if (prefix.Length > 0)
                    json.WriteString("p", prefix);
                json.WriteEndObject();
                Marshal.FinalReleaseComObject(cell);
            }
        }
        json.WriteEndArray();
    }

    static (string Kind, string Text) Held(object? value) => value switch
    {
        double number => ("n", Oracle.Exact(number)),
        string text => ("s", text),
        bool logical => ("b", logical ? "TRUE" : "FALSE"),
        int error => ("e", ErrorText(error)),
        _ => ("?", Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""),
    };

    static string ErrorText(int error)
    {
        var code = error - unchecked((int)0x800A0000) - 2000;
        return code is >= 0 and < 256 && Enum.IsDefined((FreeSlate.Xlsx.CellError)code) ? FreeSlate.Xlsx.CellErrors.Text((FreeSlate.Xlsx.CellError)code) : "#" + code;
    }

    /// <summary>A long text as its length and the start of its hash, which the check computes the same way.</summary>
    public static string Compact(string text) =>
        text.Length <= 256 ? text : $"len:{text.Length} sha:{Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)))[..16]}";

    /// <summary>Saved bytes as base64, or their length and hash where they are many.</summary>
    public static string Bytes(byte[] bytes) =>
        bytes.Length <= 8192 ? Convert.ToBase64String(bytes) : $"len:{bytes.Length} sha:{Convert.ToHexString(SHA256.HashData(bytes))[..16]}";
}
