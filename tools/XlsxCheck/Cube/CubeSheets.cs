using System.Globalization;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Excel;
using XlsxCheck.Model;

namespace XlsxCheck.Cube;

/// <summary>
/// What becomes of tables of sheets that go into the data model (questions/cube/sheets.txt): each has columns of cells one below the other,
/// <code>
/// table Numbers
/// Whole: 1 | 2 | 3
/// Money: 1.5 « #,##0.00 "€" » | 2 | 'text | d2024-01-31 | #N/A | =1/2 | true |
/// </code>
/// The engine makes the workbook; Excel is asked what is in its model once the tables were added to it, and the engine does the same.
/// </summary>
static class CubeSheets
{
    static readonly CultureInfo Plain = CultureInfo.InvariantCulture;

    static string Script => Path.Combine(Repo.Corpus, "questions", "cube", "sheets.txt");
    static string Answers => Path.ChangeExtension(Script, ".answers");

    /// <summary>The workbook with the tables, calculated.</summary>
    static Workbook Make(out List<string> tables)
    {
        var book = Workbook.Create("Start");
        book.Culture = Culture.Get("de");
        tables = [];
        Worksheet? sheet = null;
        var (column, rows) = (0, 0);
        foreach (var line in File.ReadAllLines(Script).Append("table "))
        {
            if (line.Length == 0 || line[0] == '#')
                continue;
            if (line.StartsWith("table ", StringComparison.Ordinal))
            {
                if (sheet != null)
                    sheet.AddTable(new RangeRef(0, 0, rows, column - 1), tables[^1]);
                if (line.Length == 6)
                    break;
                tables.Add(line[6..].Trim());
                (sheet, column, rows) = (book.AddSheet(tables[^1]), 0, 0);
                continue;
            }
            var colon = line.IndexOf(": ", StringComparison.Ordinal);
            sheet![0, column] = line[..colon].Replace("\\s", " ", StringComparison.Ordinal);
            var cells = (line[(colon + 2)..] + " ").Split(" | ").Select(c => c.Trim()).ToList();
            for (var row = 0; row < cells.Count; row++)
            {
                var text = cells[row];
                if (text.EndsWith('»'))
                {
                    var open = text.IndexOf('«', StringComparison.Ordinal);
                    sheet.Format(new RangeRef(row + 1, column, row + 1, column), new FormatChange { NumberFormat = text[(open + 1)..^1].Trim() });
                    text = text[..open].Trim();
                }
                Put(sheet, row + 1, column, text);
            }
            rows = Math.Max(rows, cells.Count);
            column++;
        }
        book.Recalculate();
        return book;
    }

    static void Put(Worksheet sheet, int row, int column, string text)
    {
        switch (text)
        {
            case "":
                break;
            case "true" or "false":
                sheet[row, column] = text == "true";
                break;
            case ['\'', .. var words]:
                sheet[row, column] = words.Replace("\\s", " ", StringComparison.Ordinal);
                break;
            case ['=', .. var formula]:
                sheet.SetFormula(row, column, formula);
                break;
            case ['#', ..]:
                sheet[row, column] = Enum.GetValues<CellError>().First(e => e.Text() == text);
                break;
            case ['d', .. var date]:
                sheet[row, column] = DateTime.Parse(date, Plain).ToOADate();
                break;
            default:
                sheet[row, column] = double.Parse(text, Plain);
                break;
        }
    }

    public static int Run(bool list)
    {
        using var book = Make(out var tables);
        foreach (var table in tables)
            book.Model.AddTable(book.Tables[table]!);
        var (got, wanted) = (ModelFacts.Of(book.Model), File.ReadAllLines(Answers).Skip(1).ToList());
        var (missing, more) = (wanted.Except(got).ToList(), got.Except(wanted).ToList());
        if (list)
        {
            foreach (var line in missing)
                Console.WriteLine("  Excel   " + line);
            foreach (var line in more)
                Console.WriteLine("  engine  " + line);
        }
        Console.WriteLine($"sheets into the model: {wanted.Count - missing.Count} of {wanted.Count} facts as Excel's, {more.Count} otherwise");
        return missing.Count + more.Count == 0 ? 0 : 2;
    }

    [SupportedOSPlatform("windows")]
    public static int Ask()
    {
        var folder = Path.Combine(Repo.Root, "artifacts", "xlsx", "cube");
        Directory.CreateDirectory(folder);
        var path = Path.GetFullPath(Path.Combine(folder, "sheets.xlsx"));
        List<string> tables;
        using (var book = Make(out tables))
            book.Save(path);
        using var turn = new ExcelTurn();
        turn.WaitOne();
        try
        {
            using var session = new ExcelSession { StepLimit = TimeSpan.FromSeconds(120) };
            var facts = new ModelExcel(session).Ask(path, book =>
            {
                foreach (var table in tables)
                {
                    try
                    {
                        book.Connections.Add2("WorksheetConnection_" + table, "", "WORKSHEET;" + book.FullName, book.Name + "!" + table, 7, true, false);
                    }
                    catch (Exception e) when (ModelExcel.IsFailure(e))
                    {
                        Console.WriteLine($"{table}: {ModelExcel.Reason(e)}");
                    }
                }
            }, Path.Combine(folder, "sheets-excel.xlsx"));
            File.WriteAllLines(Answers, [$"# Excel {session.Version}", .. facts]);
        }
        finally
        {
            turn.Release();
        }
        return 0;
    }
}
