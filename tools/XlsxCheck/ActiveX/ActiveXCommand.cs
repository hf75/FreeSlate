using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.ActiveX;

/// <summary>
/// The ActiveX controls of workbooks: what the engine reads of them, and whether Excel takes files with those it wrote. The Excel at hand
/// starts no such controls, which stays so: it says how many objects a sheet has, their names, classes and places, and saves the file again.
/// </summary>
sealed class ActiveXCommand : ICheckCommand
{
    public string Name => "activex";

    public string Help => "activex list files: what the engine reads of the ActiveX controls in workbooks of any format; "
        + "convert in out: writes a workbook in the format of the other name; ask files: Excel opens workbooks without macros, says what objects it finds, and saves each again beside it (.excel.xlsx, with --xls also .excel.xls)";

    public int Run(List<string> words, List<string> options)
    {
        var files = words.Skip(1).SelectMany(IEnumerable<string> (w) => Directory.Exists(w) ? Directory.GetFiles(w).Where(f => !f.Contains(".excel.", StringComparison.Ordinal)).Order(StringComparer.Ordinal) : [w]).ToList();
        switch (words.FirstOrDefault())
        {
            case "list":
                return List(files);
            case "convert" when words is [_, var from, var to]:
                using (var book = Workbook.Open(File.ReadAllBytes(from)))
                    File.WriteAllBytes(to, book.ToArray(Path.GetExtension(to).ToLowerInvariant() switch { ".xls" => WorkbookFormat.Excel97, ".xlsb" => WorkbookFormat.Binary, _ => WorkbookFormat.OpenXml }));
                return 0;
            case "ask" when OperatingSystem.IsWindows():
                return Ask(files, options.Contains("--xls"));
            default:
                Console.Error.WriteLine(Help);
                return 2;
        }
    }

    static int List(List<string> files)
    {
        var (books, controls, unknown) = (0, 0, 0);
        foreach (var file in files)
        {
            try
            {
                using var book = Workbook.Open(File.ReadAllBytes(file));
                books++;
                var lines = book.Sheets.SelectMany(s => s.Drawings.Where(d => d.ActiveX != null).Select(d => (Sheet: s, Drawing: d))).ToList();
                Console.WriteLine($"{Path.GetFileName(file)}: {lines.Count} controls");
                foreach (var (sheet, drawing) in lines)
                {
                    var active = drawing.ActiveX!;
                    controls++;
                    if (active.Kind == FreeSlate.Vba.VbaControlKind.Other)
                        unknown++;
                    Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"  [{sheet.Name}] {drawing.Name} {active.ProgramId}{(active.ProgramId.Length == 0 ? active.ClassId : "")} at {drawing.Left:0.#},{drawing.Top:0.#} {drawing.Width:0.#} by {drawing.Height:0.#} {drawing.Placement}{(drawing.Hidden ? " hidden" : "")}"
                        + $"{(active.LinkedCell.Length > 0 ? " cell " + active.LinkedCell : "")}{(active.InputRange.Length > 0 ? " entries " + active.InputRange : "")} \"{active.Caption}\" = {active.Value ?? "nothing"} picture {drawing.Picture?.Length ?? 0}"));
                }
            }
            catch (Exception e) when (e is InvalidDataException or IOException or InvalidOperationException or NotSupportedException or FormatException)
            {
                Console.WriteLine($"{Path.GetFileName(file)}: not opened: {e.Message}");
            }
        }
        Console.WriteLine($"activex list: {books} of {files.Count} workbooks with {controls} controls, {unknown} of other programs or unread");
        return 0;
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> files, bool old)
    {
        var failed = 0;
        using var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(40)))
        {
            Console.Error.WriteLine("activex: other runs have held Excel for 40 minutes; try again.");
            return 1;
        }
        try
        {
            using var excel = new ExcelSession { StepLimit = TimeSpan.FromMinutes(1) };
            foreach (var file in files)
            {
                try
                {
                    failed += excel.Step(() => Look(excel, Path.GetFullPath(file), old));
                }
                catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or System.Reflection.TargetInvocationException)
                {
                    failed++;
                    Console.WriteLine($"{Path.GetFileName(file)}: refused: {(e.InnerException ?? e).Message}");
                    if (excel.Broken)
                        break;
                    excel.CloseAll();
                }
                catch (Exception e) when (e is InvalidCastException or IOException)
                {
                    failed++;
                    Console.WriteLine($"{Path.GetFileName(file)}: not looked at: {e.Message}");
                    excel.CloseAll();
                }
            }
        }
        finally
        {
            turn.Release();
        }
        Console.WriteLine($"activex ask: {files.Count} workbooks, {failed} refused or repaired");
        return failed;
    }

    [SupportedOSPlatform("windows")]
    static int Look(ExcelSession excel, string file, bool old)
    {
        dynamic book = excel.Open(file);
        try
        {
            var repaired = Excel.Edits.Repaired(book) as string;
            Console.WriteLine($"{Path.GetFileName(file)}: {(repaired == null ? "opened" : "REPAIRED: " + repaired)}");
            foreach (dynamic sheet in book.Worksheets)
            {
                for (var i = 1; i <= (int)sheet.OLEObjects().Count; i++)
                {
                    dynamic one = sheet.OLEObjects(i);
                    string program, cell = "", entries = "";
                    try { program = (string)one.progID; } catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { program = "?"; }
                    try { (cell, entries) = ((string)one.LinkedCell, (string)one.ListFillRange); } catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
                    Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"  [{(string)sheet.Name}] {(string)one.Name} {program} type {(int)one.OLEType} at {(double)one.Left:0.#},{(double)one.Top:0.#} {(double)one.Width:0.#} by {(double)one.Height:0.#}{(cell.Length > 0 ? " cell " + cell : "")}{(entries.Length > 0 ? " entries " + entries : "")}"));
                }
                Console.WriteLine($"  [{(string)sheet.Name}] {(int)sheet.Shapes.Count} shapes");
            }
            try { book.CheckCompatibility = false; } catch (COMException) { }
            Save(book, file + ".excel.xlsx", 51);
            if (old)
                Save(book, file + ".excel.xls", 56);
            return repaired == null ? 0 : 1;
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    [SupportedOSPlatform("windows")]
    static void Save(dynamic book, string to, int format)
    {
        File.Delete(to);
        ExcelSession.Call((object)book, "SaveAs", [("Filename", to), ("FileFormat", format)]);
    }
}
