using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>Has Excel fill the small sheets of tests/corpus/xlsx/questions/errorchecks and asks it which checks their cells fail.</summary>
[SupportedOSPlatform("windows")]
static class ErrorChecksTruth
{
    /// <summary>How many checks Excel has (XlErrorChecks).</summary>
    const int Checks = 10;

    /// <summary>No longer at a time than others may have to wait: no new sheet is begun after it.</summary>
    static readonly TimeSpan Longest = TimeSpan.FromSeconds(140);

    public static int Run(List<string> files)
    {
        var read = files.Select(f => (File: f, Cases: ErrorChecksCheck.Read(f))).ToList();
        var all = read.SelectMany(f => f.Cases).ToList();
        for (var at = 0; at < all.Count;)
        {
            at = Turn.With(excel =>
            {
                var clock = Stopwatch.StartNew();
                var next = at;
                while (next < all.Count && clock.Elapsed < Longest)
                    next = Ask(excel, all, next, Math.Min(all.Count, next + 100), clock);
                return next;
            });
            foreach (var (file, cases) in read)
                ErrorChecksCheck.Write(file, cases);
            Console.Error.WriteLine($"errorchecks: {at} of {all.Count} sheets asked");
        }
        return 0;
    }

    /// <summary>
    /// Some sheets in one workbook, behind a sheet "Other" with values to refer to and one that translates: a cell that
    /// was used once widens what Excel takes for the used cells of its sheet, and what it says of blank ones there.
    /// </summary>
    static int Ask(ExcelSession excel, List<ErrorChecksCheck.Case> cases, int from, int to, Stopwatch clock)
    {
        dynamic book = excel.Application.Workbooks.Add();
        var at = from;
        try
        {
            while ((int)book.Worksheets.Count > 1)
                book.Worksheets[2].Delete();
            book.Worksheets[1].Name = "Spare";
            dynamic last = book.Worksheets.Add(Type.Missing, book.Worksheets[1]);
            last.Name = "Other";
            last.Range["A1:A5"].Value2 = 7;
            // A reference over several sheets begins with "Other": nothing may stand between it and the sheet that has one.
            for (; at < to && (at == from || clock.Elapsed < Longest && !cases[at].Steps.Exists(s => s.Value.Contains("$3d", StringComparison.Ordinal))); at++)
            {
                last = book.Worksheets.Add(Type.Missing, last);
                last.Name = "T" + (at + 1);
                try
                {
                    cases[at].Answer = Ask(book, last, cases[at]);
                }
                catch (COMException e) when (!ExcelSession.IsBusy(e))
                {
                    Console.Error.WriteLine($"errorchecks: {cases[at].Name}: {e.Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("ErrorChecksTruth", StringComparison.Ordinal))?.Trim()}");
                }
            }
        }
        finally
        {
            ExcelSession.Close(book);
        }
        return at;
    }

    static string Ask(dynamic book, dynamic sheet, ErrorChecksCheck.Case asked)
    {
        var refused = new StringBuilder();
        foreach (var (cells, what, value) in asked.Steps)
        {
            try
            {
                Apply(book, sheet, cells, what, value);
            }
            catch (Exception e) when ((e is System.Reflection.TargetInvocationException ? e.InnerException : e) is COMException && !ExcelSession.IsBusy(e))
            {
                refused.Append("refused:").Append(cells).Append(' ');
            }
        }
        try
        {
            sheet.Calculate();
        }
        catch (COMException)
        {
            // Excel calculates as it goes along; a protected sheet refuses to be calculated alone.
        }
        var answer = new StringBuilder(refused.ToString());
        // Empty cells and numbers fail nothing outside of tables (measured in the first round of questions), and each takes its time.
        var rules = asked.Steps.Exists(s => s.What is "list" or "valid");
        var all = rules || asked.Steps.Exists(s => s.What == "table");
        foreach (dynamic area in sheet.Range[asked.Asked].Areas)
        {
            object? formulas = ExcelSession.Get((object)area, "Formula"), values = ExcelSession.Get((object)area, "Value2");
            for (var r = 1; r <= (int)area.Rows.Count; r++)
            {
                for (var c = 1; c <= (int)area.Columns.Count; c++)
                {
                    var (formula, value) = ((formulas is object[,] f ? f[r, c] : formulas) as string, values is object[,] v ? v[r, c] : values);
                    if (!all && value is not string && formula is not ['=', ..])
                        continue;
                    dynamic cell = area.Cells[r, c];
                    dynamic errors = cell.Errors;
                    var failed = new List<int>();
                    for (var i = 1; i <= Checks; i++)
                    {
                        if ((bool)errors.Item[i].Value)
                            failed.Add(i);
                    }
                    if (rules && !(bool)cell.Validation.Value)
                        failed.Add(ErrorChecksCheck.Refused);
                    if (failed.Count > 0)
                        answer.Append((string)cell.Address[false, false]).Append(':').Append(string.Join(',', failed)).Append(' ');
                }
            }
        }
        return answer.ToString().TrimEnd();
    }

    static void Apply(dynamic book, dynamic sheet, string cells, string what, string value)
    {
        value = value.Replace("$here", "'" + (string)sheet.Name + "'").Replace("$3d", "'Other:" + (string)sheet.Name + "'");
        if (what == "name")
        {
            // The German Excel reads RefersTo in German, whatever language the call is made in.
            ExcelSession.Call((object)book.Names, "Add", [("Name", cells), ("RefersToLocal", Local(value))]);
            return;
        }
        dynamic range = sheet.Range[cells];
        switch (what)
        {
            case "":
                if (value.StartsWith('='))
                    ExcelSession.Set((object)range, "Formula2", value);
                else
                    ExcelSession.Set((object)range, "Value2", ErrorChecksCheck.Value(value));
                break;
            case "old":
                ExcelSession.Set((object)range, "Formula", value);
                break;
            case "array":
                ExcelSession.Set((object)range, "FormulaArray", value);
                break;
            case "typed":
                range.FormulaLocal = value;
                break;
            case "number":
                ExcelSession.Set((object)range, "NumberFormat", value);
                break;
            case "locked":
                range.Locked = value == "1";
                break;
            case "hide":
                if (char.IsAsciiDigit(cells[0]))
                    range.EntireRow.Hidden = true;
                else
                    range.EntireColumn.Hidden = true;
                break;
            case "list":
            case "valid":
                {
                    // Type, how it is refused, the operator, and the formulas in the user's language.
                    var words = value.Split('|');
                    if (what == "list")
                        range.Validation.Add(3, 1, 1, Local(value));
                    else
                        range.Validation.Add(int.Parse(words[0]), 1, int.Parse(words[1]), Local(words[2]), words.Length > 3 ? Local(words[3]) : Type.Missing);
                    break;
                }
            case "noblank":
                range.Validation.IgnoreBlank = false;
                break;
            case "table":
                {
                    dynamic table = sheet.ListObjects.Add(1, range, Type.Missing, 1);
                    if (value.Length > 0)
                        table.Name = value;
                    break;
                }
            case "merge":
                range.Merge();
                break;
            case "protect":
                sheet.Protect();
                break;
            case "clear":
                range.ClearContents();
                break;
            case "delete":
                range.Delete();
                break;
            case "insert":
                range.Insert();
                break;
            case "ignore":
                foreach (dynamic cell in range.Cells)
                    cell.Errors.Item[int.Parse(value)].Ignore = true;
                break;
            default:
                throw new InvalidOperationException("errorchecks: no word " + what);
        }

        // A formula or a constant as the user's language has it.
        string Local(string text)
        {
            if (!text.StartsWith('='))
                return what == "list" ? text.Replace(',', ';') : text.Replace('.', ',');
            dynamic spare = book.Worksheets["Spare"].Range["XFD1048576"];
            ExcelSession.Set((object)spare, "Formula", text);
            var local = (string)spare.FormulaLocal;
            spare.Clear();
            return local;
        }
    }
}
