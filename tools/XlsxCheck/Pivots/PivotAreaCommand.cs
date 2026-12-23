using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;
using XlsxCheck.Checks;
using XlsxCheck.Excel;

namespace XlsxCheck.Pivots;

/// <summary>
/// XlsxCheck pivotareas [filter…]: the parts of pivot tables the engine finds held against Excel's; with "ask" before the
/// filters Excel is asked (the files not answered before, all of them with --redo).
/// </summary>
sealed class PivotAreaCommand : ICheckCommand
{
    public string Name => "pivotareas";

    public string Help => "pivotareas [ask|show] [filter…] [--redo] [--verbose]   which cells the areas of pivot tables cover, and the areas of cells that are formatted";

    public int Run(List<string> words, List<string> options)
    {
        if (words.FirstOrDefault() == "ask" && OperatingSystem.IsWindows())
            return Ask(PivotAreaFile.All(words.Skip(1)).Where(f => options.Contains("--redo") || !f.Answered).ToList());
        if (words.FirstOrDefault() == "show")
            return Show(PivotAreaFile.All(words.Skip(1)));
        return Check(PivotAreaFile.All(words), options.Contains("--verbose"));
    }

    /// <summary>The tables of the files as text, to write questions about them.</summary>
    static int Show(List<PivotAreaFile> files)
    {
        foreach (var file in files)
        {
            var (book, _) = file.Make();
            using (book)
            {
                var table = book.Sheet("P")!.PivotTables[0];
                var range = table.TableRange;
                Console.WriteLine($"{file.Name}: {range}");
                for (var r = range.Row; r <= range.LastRow; r++)
                    Console.WriteLine($"{r + 1,4} " + string.Join("|", Enumerable.Range(range.Column, range.Columns).Select(c => table.Sheet.Text(r, c).PadRight(14))));
            }
        }
        return 0;
    }

    // ---------------------------------------------------------------- Excel

    const int OpenXmlWorkbook = 51;

    [SupportedOSPlatform("windows")]
    static int Ask(List<PivotAreaFile> files)
    {
        if (files.Count == 0)
        {
            Console.WriteLine("pivotareas ask: every file answered before");
            return 0;
        }
        var temp = Path.Combine(Path.GetTempPath(), "FreeSlate-pivotareas-" + Environment.ProcessId);
        Directory.CreateDirectory(temp);
        var failed = 0;
        try
        {
            // The questions first, then Excel's turn.
            var sources = files.Select(file =>
            {
                var path = Path.Combine(temp, file.Name + ".xlsx");
                var (book, tables) = file.Make();
                using (book)
                {
                    for (var i = 0; i < tables.Count; i++)
                    {
                        if (file.Questions[i].Verb is "area" or "blank")
                            PivotAreaFile.Give(tables[i], file.Questions[i]);
                    }
                    book.Save(path);
                }
                return path;
            }).ToList();
            using var turn = new ExcelTurn();
            if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
                throw new TimeoutException("Another run has held Excel for 30 minutes.");
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
            for (var f = 0; f < files.Count; f++)
            {
                var file = files[f];
                var result = Path.Combine(temp, file.Name + "-excel.xlsx");
                try
                {
                    var notes = excel.Step(() => Play(excel, file, sources[f], result));
                    file.Save(Read(file, result, notes), excel.Version);
                    Console.WriteLine($"  {file.Name}: {file.Questions.Count} questions");
                }
                catch (Exception e) when (e is System.Reflection.TargetInvocationException or System.Runtime.InteropServices.COMException or IOException)
                {
                    failed++;
                    Console.WriteLine($"  {file.Name} failed: {Com.Message(e)}");
                    if (excel.Broken)
                        break;
                    excel.CloseAll();
                }
            }
            turn.Release();
        }
        finally
        {
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"pivotareas ask: {files.Count - failed} files asked, {failed} failed");
        return failed;
    }

    /// <summary>The copies of the table refreshed, then cells filled as the questions say; what else Excel said of each.</summary>
    [SupportedOSPlatform("windows")]
    static List<List<string>> Play(ExcelSession excel, PivotAreaFile file, string source, string result)
    {
        var book = excel.OpenInEnglish(source, local: false);
        var notes = file.Questions.Select(_ => new List<string>()).ToList();
        try
        {
            var sheets = Com.Get(book, "Worksheets");
            object Table(int i) => Com.Call(Com.Get(sheets, "Item", "Q" + (i + 1)), "PivotTables", 1)!;
            Com.Call(Com.Get(Table(0), "PivotCache"), "Refresh");
            excel.WaitReady();
            var app = (object)excel.Application;
            for (var i = 0; i < file.Questions.Count; i++)
            {
                var question = file.Questions[i];
                if (question.Verb is "area" or "blank")
                    continue;
                var sheet = Com.Get(sheets, "Item", "Q" + (i + 1))!;
                try
                {
                    object range;
                    if (question.Verb == "cells")
                    {
                        var parts = question.Arg(0).Split(',').Select(part => Com.Get(sheet, "Range", part)!).ToArray();
                        range = parts.Length == 1 ? parts[0] : Com.Call(app, "Union", parts)!;
                    }
                    else
                    {
                        Com.Call(sheet, "Activate");
                        Com.Call(Table(i), "PivotSelect", question.Arg(0), int.Parse(question.Arg(1), System.Globalization.CultureInfo.InvariantCulture), true);
                        range = Com.Get(app, "Selection")!;
                        notes[i].Add("selected " + Com.Get(range, "Address", false, false));
                    }
                    Com.Set(Com.Get(range, "Interior"), "Color", 0x00FFFF);
                }
                catch (Exception e) when (Com.Refused(e))
                {
                    notes[i].Add("refused");
                }
            }
            Com.Busy(() => ExcelSession.Call(book, "SaveAs", [("Filename", result), ("FileFormat", OpenXmlWorkbook)]));
        }
        finally
        {
            Com.Busy(() => Com.Call(book, "Close", false));
        }
        return notes;
    }

    static List<List<string>> Read(PivotAreaFile file, string result, List<List<string>> notes)
    {
        using var book = Workbook.Open(File.ReadAllBytes(result));
        for (var i = 0; i < file.Questions.Count; i++)
            notes[i].AddRange(Says(file.Questions[i], book.Sheet("Q" + (i + 1))!.PivotTables[0]));
        return notes;
    }

    /// <summary>What a table says after a question: the cells filled, and its formats where they are not the question's.</summary>
    static List<string> Says(PivotStep question, PivotTable table)
    {
        var lines = new List<string>();
        var range = table.TableRange;
        // A column and a row more than the table has: what is filled beside it shows as well.
        var filled = PivotAreaFile.Filled(table.Sheet, new RangeRef(Math.Max(0, range.Row - 1), Math.Max(0, range.Column - 1), range.LastRow + 1, range.LastColumn + 1));
        if (question.Verb != "cells" || filled != question.Arg(0))
            lines.Add("fills " + filled);
        var formats = PivotAreaFile.Formats(table.Root);
        if (question.Verb != "area")
            lines.AddRange(formats.Count == 0 ? ["no format"] : formats.Select(f => "format " + f));
        else if (formats.Count != 1 || Known(formats[0]) != Known(PivotAreaFile.Text(PivotAreaFile.Area(question.Args, XNamespace.None))))
            lines.AddRange(formats.Count == 0 ? ["no format"] : formats.Select(f => "format " + f));
        return lines;

        // What Excel adds without a meaning.
        static string Known(string format) => string.Join(" ", format.Split(' ').Where(w => w is not ("fieldPosition=0" or "type=normal" or "dataOnly=1" or "outline=1")).Order(StringComparer.Ordinal));
    }

    // ---------------------------------------------------------------- the engine

    static int Check(List<PivotAreaFile> files, bool verbose)
    {
        var (same, other, unasked) = (0, 0, 0);
        foreach (var file in files)
        {
            if (file.Answers() is not { } answers)
            {
                unasked++;
                continue;
            }
            var (book, tables) = file.Make();
            using (book)
            {
                var wrong = 0;
                for (var i = 0; i < file.Questions.Count; i++)
                {
                    var question = file.Questions[i];
                    List<string> got;
                    try
                    {
                        got = Engine(question, tables[i]);
                    }
                    catch (InvalidOperationException)
                    {
                        got = ["refused"];
                    }
                    // Of cells the areas alone are asked for: what is filled beside the table shows in Excel's answer.
                    if (question.Verb == "cells" && got.SequenceEqual(answers[i].Where(a => !a.StartsWith("fills ", StringComparison.Ordinal))))
                    {
                        same++;
                        continue;
                    }
                    // Of a selection by names the cells filled and the area.
                    if (question.Verb == "pick" && got.SequenceEqual(answers[i].Where(a => !a.StartsWith("selected ", StringComparison.Ordinal))))
                    {
                        same++;
                        continue;
                    }
                    // Of an area given what counts is the cells it fills: Excel writes some of them in other words when it saves.
                    if (question.Verb is "area" or "blank" && got.Count > 0 && got[0] == answers[i][0] && got.Contains("no format") == answers[i].Contains("no format"))
                    {
                        same++;
                        continue;
                    }
                    if (got.SequenceEqual(answers[i]) || got.FirstOrDefault() == "refused" && answers[i].FirstOrDefault() == "refused")
                    {
                        same++;
                        continue;
                    }
                    other++;
                    wrong++;
                    if (verbose || wrong <= 5)
                        Console.WriteLine($"  {file.Name}: {question.Text}\n      Excel  {string.Join(" | ", answers[i])}\n      engine {string.Join(" | ", got)}");
                }
                if (!verbose && wrong > 5)
                    Console.WriteLine($"  {file.Name}: {wrong - 5} more");
            }
        }
        Console.WriteLine($"pivotareas: {files.Count} tables, {same} answers as Excel's, {other} otherwise{(unasked > 0 ? $", {unasked} files not asked yet" : "")}");
        return other;
    }

    static List<string> Engine(PivotStep question, PivotTable table)
    {
        if (question.Verb == "cells")
        {
            var given = question.Arg(0).Split(',').Select(part => RangeRef.Parse(part)).ToList();
            var parts = given.SelectMany(r => new PivotReport(table).Areas(r)).Select(a => "format " + PivotAreaFile.Text(a.Write(XNamespace.None))).ToList();
            return parts.Count == 0 ? ["no format"] : parts;
        }
        if (question.Verb == "pick")
        {
            // XlPTSelectionMode, with xlFirstRow (256).
            var mode = int.Parse(question.Arg(1), System.Globalization.CultureInfo.InvariantCulture);
            var cells = (mode & 255) switch { 0 => PivotAreaCells.LabelsAndValues, 1 => PivotAreaCells.Labels, 2 => PivotAreaCells.Values, 3 => PivotAreaCells.Corner, 4 => PivotAreaCells.TopRight, _ => PivotAreaCells.Button };
            try
            {
                var area = table.Area(question.Arg(0), cells, (mode & 256) != 0);
                table.Format(area, new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) });
                return ["fills " + PivotAreaFile.Filled(table.Sheet, table.TableRange), "format " + PivotAreaFile.Text(area.Write(XNamespace.None))];
            }
            catch (Exception e) when (e is ArgumentException or InvalidOperationException)
            {
                return ["refused", "no format"];
            }
        }
        PivotAreaFile.Give(table, question);
        table.Layout();
        return Says(question, table);
    }
}
