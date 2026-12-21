using System.Globalization;
using System.Text;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Checks;

/// <summary>
/// Holds the engine against what Excel makes of comma-separated files (tests/corpus/xlsx/csv, answered by `XlsxCheck
/// csvtruth`): each file read the two ways, English (as code opens it) and German (as the Explorer opens it here), with
/// its sheet's name, the cells' values, formulas and number formats, and the bytes Excel writes saving the sheet as CSV,
/// CSV UTF-8, Text (Tab delimited) and Unicode Text; and the bytes Excel writes for the workbooks of <see cref="CsvBooks"/>.
/// </summary>
public static class CsvCheck
{
    /// <summary>Excel's kinds of text file as the engine writes them: CSV, CSV UTF-8, Text (Tab delimited), Unicode Text.</summary>
    static readonly (string Key, CsvEncoding Encoding, bool TabDelimited)[] Saves =
        [("csv", CsvEncoding.Windows1252, false), ("utf8", CsvEncoding.Utf8, false), ("txt", CsvEncoding.Windows1252, true), ("unicode", CsvEncoding.Utf16, false)];

    public static int Run(bool verbose)
    {
        var folder = Path.Combine(Repo.Corpus, "csv");
        var (cellsSame, cellsOther, savedSame, savedOther, files) = (0, 0, 0, 0, 0);
        var report = new List<string>();
        foreach (var answer in Directory.GetFiles(folder, "*.json").Order(StringComparer.Ordinal))
        {
            var name = Path.GetFileNameWithoutExtension(answer);
            using var json = JsonDocument.Parse(File.ReadAllBytes(answer));
            var root = json.RootElement;
            // The day Excel answered: answers without one were made on the 21st of December 2026.
            var day = root.TryGetProperty("date", out var d) ? DateTime.ParseExact(d.GetString()!, "yyyy-MM-dd", CultureInfo.InvariantCulture) : new DateTime(2026, 12, 21);
            files++;
            foreach (var mode in CsvTruth.Modes)
            {
                var excel = root.GetProperty(mode);
                var culture = mode == "en" ? Culture.EnUS : Culture.DeDE;
                var options = new CsvOptions { Culture = culture, Clock = () => day.AddHours(12) };
                Worksheet sheet;
                Workbook book;
                if (name.StartsWith("book-", StringComparison.Ordinal))
                {
                    var make = CsvBooks.All.FirstOrDefault(b => b.Name == name[5..]).Make;
                    if (make == null)
                        continue;
                    book = make();
                    sheet = book.Sheets[0];
                }
                else
                {
                    var input = Directory.GetFiles(folder, name + ".*").First(f => Path.GetExtension(f) != ".json");
                    book = Workbook.OpenCsv(input, options);
                    sheet = book.Sheets[0];
                    var differences = Cells(sheet, excel);
                    // The formulas as a workbook saved keeps them, with what marks them (ca: to be calculated).
                    if (excel.TryGetProperty("xlsx", out var xlsx))
                    {
                        var theirs = xlsx.EnumerateArray().Select(l => l.GetString()!).ToList();
                        var mine = CsvTruth.Formulas(new MemoryStream(book.ToArray()));
                        foreach (var line in theirs.Except(mine))
                            differences.Add($"saved: Excel {line}, engine {mine.FirstOrDefault(m => m.Split(' ')[0] == line.Split(' ')[0]) ?? "nothing"}");
                        foreach (var line in mine.Where(m => !theirs.Any(t => t.Split(' ')[0] == m.Split(' ')[0])))
                            differences.Add($"saved: Excel nothing, engine {line}");
                    }
                    if ((string)excel.GetProperty("sheet").GetString()! != sheet.Name)
                        differences.Add($"sheet: Excel {excel.GetProperty("sheet").GetString()}, engine {sheet.Name}");
                    if (differences.Count == 0)
                        cellsSame++;
                    else
                    {
                        cellsOther++;
                        report.Add($"{Path.GetFileName(input)} ({mode}): " + string.Join("\n      ", differences.Take(verbose ? int.MaxValue : 12)));
                    }
                }
                foreach (var (key, encoding, tabs) in Saves)
                {
                    if (!excel.TryGetProperty(key, out var saved))
                        continue;
                    var mine = CsvTruth.Bytes(sheet.ToCsv(new CsvOptions { Culture = culture, Encoding = encoding, TabDelimited = tabs }));
                    var theirs = saved.GetString()!;
                    if (mine == theirs)
                        savedSame++;
                    else
                    {
                        savedOther++;
                        report.Add($"{name} ({mode}) saved as {key}:\n      Excel  {Shown(theirs, encoding)}\n      engine {Shown(mine, encoding)}");
                    }
                }
                book.Dispose();
            }
        }
        foreach (var line in verbose ? report : report.Take(60))
            Console.WriteLine("  " + line);
        Console.WriteLine($"csv: {files} files, read {cellsSame + cellsOther} times: {cellsSame} as Excel reads them, {cellsOther} otherwise; "
                          + $"saved {savedSame + savedOther} times: {savedSame} as Excel saves them, {savedOther} otherwise");
        return cellsOther + savedOther == 0 ? 0 : 1;
    }

    /// <summary>Where the engine's cells differ from Excel's: values, formulas, number formats, cells only one has.</summary>
    static List<string> Cells(Worksheet sheet, JsonElement excel)
    {
        var differences = new List<string>();
        var seen = new HashSet<(int, int)>();
        // The formulas as the workbook Excel saved keeps them, where the answer has it: Excel shows those it read
        // from a file without the at signs it shows once the workbook is saved and opened again.
        var kept = new Dictionary<string, string>();
        if (excel.TryGetProperty("xlsx", out var xlsx))
        {
            foreach (var line in xlsx.EnumerateArray().Select(l => l.GetString()!))
                kept[line[..line.IndexOf(' ')]] = "=" + line[(line.IndexOf('>') + 1)..];
        }
        if (excel.TryGetProperty("cells", out var cells))
        {
            foreach (var cell in cells.EnumerateArray())
            {
                var at = CellRef.Parse(cell.GetProperty("at").GetString()!);
                seen.Add((at.Row, at.Column));
                var file = kept.TryGetValue(at.ToString(), out var formula);
                var theirs = Describe(cell.GetProperty("k").GetString()!, cell.GetProperty("v").GetString()!,
                    file ? formula : cell.TryGetProperty("f", out var f) ? f.GetString() : null, cell.TryGetProperty("nf", out var nf) ? nf.GetString()! : "General");
                var mine = Describe(sheet, at.Row, at.Column, file);
                if (mine != theirs)
                    differences.Add($"{at}: Excel {theirs}, engine {mine}");
            }
        }
        if (sheet.UsedRange is { } used)
        {
            for (var row = used.Row; row <= used.LastRow; row++)
            {
                for (var column = used.Column; column <= used.LastColumn; column++)
                {
                    if (!seen.Contains((row, column)) && (!sheet[row, column].IsEmpty || sheet.Formula(row, column) != null))
                        differences.Add($"{new CellRef(row, column)}: Excel nothing, engine {Describe(sheet, row, column, false)}");
                }
            }
        }
        return differences;
    }

    /// <summary>A cell as the check compares it; a format's code without the quotation marks and backslashes that only escape.</summary>
    static string Describe(string kind, string value, string? formula, string format) =>
        $"{(formula != null ? formula + " " : "")}{kind} {value} [{format.Replace("\"", "", StringComparison.Ordinal).Replace("\\", "", StringComparison.Ordinal)}]";

    static string Describe(Worksheet sheet, int row, int column, bool file)
    {
        var value = sheet[row, column];
        var (kind, text) = value.Kind switch
        {
            ValueKind.Number => ("n", Oracle.Exact(value.Number)),
            ValueKind.Text => ("s", value.Text),
            ValueKind.Logical => ("b", value.Logical ? "TRUE" : "FALSE"),
            ValueKind.Error => ("e", CellErrors.Text(value.Error)),
            _ => ("empty", ""),
        };
        var formula = sheet.Formula(row, column) is { } written ? file ? written : sheet.Shown(row, column, Culture.EnUS, braces: false) : null;
        return Describe(kind, CsvTruth.Compact(text), formula, sheet.Style(row, column).NumberFormatCode);
    }

    /// <summary>Saved bytes as the report shows them: the text with its line breaks and controls written out.</summary>
    static string Shown(string saved, CsvEncoding encoding)
    {
        if (saved.StartsWith("len:", StringComparison.Ordinal))
            return saved;
        var bytes = Convert.FromBase64String(saved);
        var text = encoding switch
        {
            CsvEncoding.Utf8 => Encoding.UTF8.GetString(bytes),
            CsvEncoding.Utf16 => Encoding.Unicode.GetString(bytes),
            _ => Encoding.Latin1.GetString(bytes),
        };
        var shown = new StringBuilder();
        foreach (var c in text)
            shown.Append(c switch { '\r' => "\\r", '\n' => "\\n", '\t' => "\\t", < ' ' or (>= '\u007f' and < '\u00a0') => $"\\x{(int)c:x2}", _ => c.ToString() });
        return shown.ToString();
    }
}
