using System.Diagnostics;
using System.Runtime.Versioning;
using System.Text.Json;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using XlsxCheck.Checks;
using XlsxCheck.Excel;

namespace XlsxCheck.Binary;

/// <summary>
/// The check of what Excel makes of the engine's .xlsb: each workbook is opened by the engine and written as a binary one,
/// Excel opens that (without repairing it) and saves it as .xlsx, and this has to be what Excel saved of the workbook
/// itself: the cells with their values, formulas and formats, and every part element by element. What Excel saved is
/// kept and asked for again only where the engine writes something else.
/// </summary>
[SupportedOSPlatform("windows")]
static class OpenCheck
{
    /// <summary>
    /// Has Excel open the sample of `small`, a workbook the engine made with a little of everything, as .xlsx, as .xlsb and
    /// as .xlsb with a password, and a workbook with macros as .xlsb: whether it says the same of all.
    /// </summary>
    public static int Sample(int show)
    {
        var folder = Directory.CreateDirectory(Path.Combine(XlsbBooks.Root, "sample")).FullName;
        string Here(string name) => Path.Combine(folder, name);
        File.WriteAllBytes(Here("sample.xlsx"), BinarySteps.Everything());
        using (var book = Workbook.Open(Here("sample.xlsx")))
        {
            book.Save(Here("sample.xlsb"));
            book.Save(Here("closed.xlsb"), "wide open");
        }
        List<(string, string)> files = [(Here("sample.xlsx"), Here("sample.xlsx.excel.xlsx")), (Here("sample.xlsb"), Here("sample.xlsb.excel.xlsx"))];
        if (Path.Combine(FeatureBooks.Folder("macros"), "excel.xlsb") is var macros && File.Exists(macros))
        {
            using var book = Workbook.Open(File.ReadAllBytes(macros));
            book.Save(Here("macros.xlsb"));
            files.Add((Here("macros.xlsb"), Here("macros.xlsb.excel.xlsx")));
        }
        var answers = XlsbTruth.Open(files).Concat(XlsbTruth.Open([(Here("closed.xlsb"), Here("closed.xlsb.excel.xlsx"))], "wide open")).ToList();
        foreach (var (file, answer) in answers)
            Console.WriteLine($"  {Path.GetFileName(file)}: {JsonSerializer.Serialize(answer)}");
        using var truth = OpcPackage.Open(File.ReadAllBytes(Here("sample.xlsx.excel.xlsx")));
        var compare = new MarkupCompare(show) { Saved = true };
        var alike = 0;
        foreach (var name in new[] { "sample.xlsb", "closed.xlsb" })
        {
            using var answer = OpcPackage.Open(File.ReadAllBytes(Here(name + ".excel.xlsx")));
            alike += compare.Packages(name, truth, answer, []) ? 1 : 0;
        }
        compare.Print(100);
        var refused = answers.Count(a => a.Value.ContainsKey("error"));
        Console.WriteLine($"xlsbwrite sample: {answers.Count} workbooks of the engine, {refused} refused, {alike} of 2 as Excel finds the .xlsx");
        return refused;
    }

    sealed record Asked(string Name, string Truth, string Ours, string Answer, string Note);

    public static int Run(List<(string Name, string Source, string Truth)> chosen, List<string> filters, int show, List<string> parts, bool ask, string folder)
    {
        var work = new List<Asked>();
        var (unwritten, repaired, refused) = (0, 0, 0);
        var time = Stopwatch.StartNew();
        foreach (var (name, source, truth) in chosen.Where(n => filters.Count == 0 || filters.Any(f => n.Name.Contains(f, StringComparison.OrdinalIgnoreCase))))
        {
            if (!File.Exists(source) || !File.Exists(truth))
                continue;
            var here = Path.Combine(XlsbBooks.Root, folder, name.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(here);
            var asked = new Asked(name, truth, Path.Combine(here, "ours.xlsb"), Path.Combine(here, "excel.xlsx"), Path.Combine(here, "excel.json"));
            try
            {
                using var book = Workbook.Open(File.ReadAllBytes(source));
                var written = book.ToArray(WorkbookFormat.Binary);
                if (!File.Exists(asked.Ours) || !File.ReadAllBytes(asked.Ours).AsSpan().SequenceEqual(written))
                {
                    File.WriteAllBytes(asked.Ours, written);
                    File.Delete(asked.Note);
                }
                work.Add(asked);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                unwritten++;
                Console.WriteLine($"  {name}: not written: {e.GetType().Name}: {e.Message}\n{e.StackTrace?.Split('\n').FirstOrDefault()}");
            }
        }
        var open = work.Where(w => !File.Exists(w.Note)).ToList();
        Console.WriteLine($"{work.Count} workbooks written, {open.Count} of them otherwise than Excel saw them last; {time.Elapsed.TotalSeconds:0} s");
        if (ask)
        {
            // A few at a time, so that what was asked is kept where a run ends early.
            foreach (var some in open.Chunk(25))
            {
                foreach (var (file, answer) in XlsbTruth.Open([.. some.Select(w => (w.Ours, w.Answer))]))
                    File.WriteAllText(some.First(w => w.Ours == file).Note, JsonSerializer.Serialize(answer) + "\n");
            }
            Console.WriteLine($"asked; {time.Elapsed.TotalSeconds:0} s");
        }
        // The texts are compared where the cells are: Excel counts them anew where it writes pivot tables' cells again.
        var compare = new MarkupCompare(show) { Saved = true, Leave = ["sharedStrings"] };
        var (sheets, others, cells, books, alike) = (0, 0, 0L, 0, 0);
        var lines = new List<string>();
        foreach (var asked in work.Where(w => File.Exists(w.Note)))
        {
            using var note = JsonDocument.Parse(File.ReadAllText(asked.Note));
            if (note.RootElement.TryGetProperty("error", out var error))
            {
                refused++;
                Console.WriteLine($"  {asked.Name}: Excel does not open it: {error.GetString()}");
                continue;
            }
            if (note.RootElement.GetProperty("open").TryGetProperty("caption", out var caption) && XlsbTruth.Repaired(caption.GetString()))
            {
                repaired++;
                Console.WriteLine($"  {asked.Name}: repaired");
            }
            books++;
            using var truth = OpcPackage.Open(File.ReadAllBytes(asked.Truth));
            using var answer = OpcPackage.Open(File.ReadAllBytes(asked.Answer));
            var same = compare.Packages(asked.Name, truth, answer, parts);
            if (parts.Count > 0 && !parts.Contains("cells"))
                continue;
            using var theirs = Repo.Opened(File.ReadAllBytes(asked.Truth), WorkbookFormat.OpenXml);
            using var ours = Repo.Opened(File.ReadAllBytes(asked.Answer), WorkbookFormat.OpenXml);
            if (theirs.Sheets.Count != ours.Sheets.Count)
                lines.Add($"{asked.Name}: {theirs.Sheets.Count} sheets -> {ours.Sheets.Count}");
            for (var i = 0; i < Math.Min(theirs.Sheets.Count, ours.Sheets.Count); i++)
            {
                var (x, y) = (theirs.Sheets[i], ours.Sheets[i]);
                if (!x.HasCells || !y.HasCells)
                    continue;
                var found = new List<string>();
                try
                {
                    x.Load();
                    y.Load();
                    cells += RoundtripCheck.SameSheet(x, y, found, markup: false);
                }
                catch (Exception e) when (e is InvalidDataException or FormatException or System.Xml.XmlException)
                {
                    found.Add($"{x.Name}: does not read: {e.Message}");
                }
                if (found.Count == 0)
                    sheets++;
                else
                {
                    others++;
                    same = false;
                    lines.AddRange(found.Take(show).Select(n => asked.Name + " " + n));
                }
            }
            alike += same ? 1 : 0;
        }
        foreach (var line in lines)
            Console.WriteLine("  " + line);
        Console.WriteLine("differences (how often, in how many workbooks):");
        compare.Print(400);
        Console.WriteLine($"xlsbwrite excel: {work.Count} workbooks written, {unwritten} not; Excel opened {books}, repaired {repaired}, refused {refused}, was not asked for {work.Count - books - refused}; "
            + $"{alike} the same in everything; parts {compare.Parts.Sum(p => p.Value.Same)} the same, {compare.Parts.Sum(p => p.Value.Other)} otherwise; "
            + $"sheets' cells {sheets} the same, {others} otherwise ({cells} cells); {time.Elapsed.TotalSeconds:0} s");
        return unwritten + repaired + refused == 0 ? 0 : 1;
    }
}
