using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate.Xlsx;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

/// <summary>Has Excel fill the tables of tests/corpus/xlsx/questions/flashfill (Range.FlashFill) and notes the cells that changed.</summary>
[SupportedOSPlatform("windows")]
static class FlashFillTruth
{
    /// <summary>No longer at a time than others may have to wait.</summary>
    static readonly TimeSpan Longest = TimeSpan.FromSeconds(140);

    public static int Run(List<string> files, bool redo)
    {
        var read = files.Select(f => (File: f, Cases: FlashFillCheck.Read(f))).ToList();
        var all = read.SelectMany(f => f.Cases).SelectMany(c => c.Questions.Select(q => (Case: c, Question: q))).Where(q => redo || q.Question.Answer == null).ToList();
        for (var at = 0; at < all.Count;)
        {
            at = Turn.With(excel =>
            {
                var clock = Stopwatch.StartNew();
                var next = at;
                while (next < all.Count && clock.Elapsed < Longest)
                {
                    dynamic book = excel.Application.Workbooks.Add();
                    try
                    {
                        for (var end = Math.Min(all.Count, next + 50); next < end && clock.Elapsed < Longest; next++)
                        {
                            dynamic sheet = book.Worksheets.Add();
                            try
                            {
                                all[next].Question.Answer = Ask(sheet, all[next].Case, all[next].Question);
                            }
                            catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException && !ExcelSession.IsBusy(e))
                            {
                                Console.Error.WriteLine($"flashfill: {all[next].Case.Name}: {all[next].Question.Cells}: {(e.InnerException ?? e).Message}");
                            }
                        }
                    }
                    finally
                    {
                        ExcelSession.Close(book);
                    }
                }
                return next;
            });
            foreach (var (file, cases) in read)
                FlashFillCheck.Write(file, cases);
            Console.Error.WriteLine($"flashfill: {at} of {all.Count} questions asked");
        }
        return 0;
    }

    static string Ask(dynamic sheet, FlashFillCheck.Case asked, FlashFillCheck.Question question)
    {
        for (var r = 0; r < asked.Rows.Count; r++)
        {
            for (var c = 0; c < asked.Rows[r].Length; c++)
                Fill(sheet, r, c, asked.Rows[r][c]);
        }
        foreach (var (cells, what, value) in asked.Steps)
        {
            switch (what)
            {
                case "format":
                    ExcelSession.Set((object)sheet.Range[cells], "NumberFormat", value);
                    break;
                case "table":
                    sheet.ListObjects.Add(1, sheet.Range[cells], Type.Missing, 1);
                    break;
                case "hide":
                    if (char.IsAsciiDigit(cells[0]))
                        sheet.Range[cells].EntireRow.Hidden = true;
                    else
                        sheet.Range[cells].EntireColumn.Hidden = true;
                    break;
                case "set":
                    ExcelSession.Set((object)sheet.Range[cells], "Value2", FlashFillCheck.Value(value)!);
                    break;
                case "flash":
                    sheet.Range[cells].FlashFill();
                    break;
                case "clear":
                    sheet.Range[cells].ClearContents();
                    break;
                case "merge":
                    sheet.Range[cells].Merge();
                    break;
                default:
                    throw new InvalidOperationException("flashfill: no word " + what);
            }
        }
        foreach (var (cell, text) in question.Typed)
            Fill(sheet, cell.Row, cell.Column, text);
        sheet.Calculate();
        var range = question.Range(asked);
        // Beyond the table on every side, to see how far it goes.
        var (rows, columns) = (Math.Max(asked.Rows.Count, range.LastRow + 1) + 3, Math.Max(asked.Rows.Max(r => r.Length), range.LastColumn + 1) + 2);
        rows = Math.Min(rows, 400);
        var before = State(sheet, rows, columns);
        try
        {
            sheet.Range[range.ToString()].FlashFill();
        }
        catch (COMException e) when (!ExcelSession.IsBusy(e))
        {
            return "refused";
        }
        var after = State(sheet, rows, columns);
        var changed = new List<string>();
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (before[r, c] != after[r, c])
                    changed.Add($"{new CellRef(r, c)}={after[r, c]}");
            }
        }
        return string.Join(" | ", changed);
    }

    static void Fill(dynamic sheet, int row, int column, string text)
    {
        if (FlashFillCheck.Value(text) is not { } value)
            return;
        dynamic cell = sheet.Cells[row + 1, column + 1];
        if (text[0] == '~')
        {
            cell.FormulaLocal = text[1..];
            return;
        }
        if (value is string s && text[0] == '=')
            ExcelSession.Set((object)cell, "Formula", s);
        else if (value is string word)
        {
            // A text is one whatever it reads as: Excel would take "12" and "1.2.2024" for a number and a day.
            cell.Value2 = word;
            if (cell.Value2 is not string held || held != word)
                cell.Value2 = "'" + word;
        }
        else
            cell.Value2 = value;
        if (text.StartsWith("d:", StringComparison.Ordinal))
            ExcelSession.Set((object)cell, "NumberFormat", "m/d/yyyy");
    }

    static string[,] State(dynamic sheet, int rows, int columns)
    {
        var state = new string[rows, columns];
        dynamic range = sheet.Range[sheet.Cells[1, 1], sheet.Cells[rows, columns]];
        var values = (object[,])range.Value2;
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < columns; c++)
            {
                if (values[r + 1, c + 1] is not { } value)
                {
                    state[r, c] = "";
                    continue;
                }
                dynamic cell = sheet.Cells[r + 1, c + 1];
                var format = (string)ExcelSession.Get((object)cell, "NumberFormat")!;
                state[r, c] = FlashFillCheck.Text(value is int error ? "#" + error : value, format == "General" ? null : format);
            }
        }
        return state;
    }
}
