using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Skia;
using XlsxCheck.Excel;
using XlsxCheck.View;

namespace XlsxCheck.ActiveX;

/// <summary>
/// The ActiveX controls of workbooks: what the engine reads of them, and whether Excel takes files with those it wrote. The Excel at hand
/// starts no such controls, which stays so: it says how many objects a sheet has, their names, classes and places, and saves the file again.
/// </summary>
sealed class ActiveXCommand : ICheckCommand
{
    public string Name => "activex";

    public string Help => "activex list files: what the engine reads of the ActiveX controls in workbooks of any format, with --all every property; "
        + "looks files: the pictures Excel kept of controls beside those the engine makes, --out=folder keeps both; convert in out: writes a workbook in the format of the other name, with --draw after making the pictures of its controls anew; make folder: writes workbooks with new controls of every kind; show folder: pictures of a window whose controls are worked; ask files: Excel opens workbooks without macros, says what objects it finds, and saves each again beside it (.excel.xlsx, with --formats also .excel.xlsb and .excel.xls)";

    public int Run(List<string> words, List<string> options)
    {
        var files = words.Skip(1).SelectMany(IEnumerable<string> (w) => Directory.Exists(w) ? Directory.GetFiles(w).Where(f => !f.Contains(".excel.", StringComparison.Ordinal)).Order(StringComparer.Ordinal) : [w]).ToList();
        switch (words.FirstOrDefault())
        {
            case "list":
                return List(files, options.Contains("--all"));
            case "looks":
                return Looks(files, options.Find(o => o.StartsWith("--out=", StringComparison.Ordinal))?[6..]);
            case "convert" when words is [_, var from, var to]:
                using (var book = Workbook.Open(File.ReadAllBytes(from)))
                {
                    if (options.Contains("--draw"))
                    {
                        foreach (var control in book.Sheets.SelectMany(s => s.Drawings).Select(d => d.ActiveX).OfType<ActiveXControl>())
                            control.Draw();
                    }
                    File.WriteAllBytes(to, book.ToArray(Path.GetExtension(to).ToLowerInvariant() switch { ".xls" => WorkbookFormat.Excel97, ".xlsb" => WorkbookFormat.Binary, _ => WorkbookFormat.OpenXml }, to.Contains("secret", StringComparison.Ordinal) ? "abc" : null));
                }
                return 0;
            case "make" when words is [_, var folder]:
                Directory.CreateDirectory(folder);
                using (var book = ActiveXSteps.All())
                {
                    // Copies too: one beside its control, one on another sheet, all with their sheet.
                    var sheet = book.Sheets[0];
                    sheet.Drawings[0].CopyTo(sheet, 300, 20);
                    sheet.Drawings[1].CopyTo(book.Sheets[1], 30, 30);
                    book.CopySheet(sheet);
                    foreach (var (extension, format) in new[] { ("xlsx", WorkbookFormat.OpenXml), ("xlsb", WorkbookFormat.Binary), ("xls", WorkbookFormat.Excel97) })
                        File.WriteAllBytes(Path.Combine(folder, "ax-made." + extension), book.ToArray(format));
                    File.WriteAllBytes(Path.Combine(folder, "ax-secret.xls"), book.ToArray(WorkbookFormat.Excel97, "abc"));
                }
                using (var book = ActiveXSteps.Used())
                {
                    foreach (var (extension, format) in new[] { ("xlsx", WorkbookFormat.OpenXml), ("xlsb", WorkbookFormat.Binary), ("xls", WorkbookFormat.Excel97) })
                        File.WriteAllBytes(Path.Combine(folder, "ax-worked." + extension), book.ToArray(format));
                }
                using (var book = Workbook.Create("Sheet1"))
                {
                    var sheet = book.Sheets[0];
                    sheet.AddControl(ControlKind.CheckBox, 20, 20, 80, 18);
                    sheet.AddControl(ControlKind.Button, 20, 60, 80, 18);
                    foreach (var (extension, format) in new[] { ("xlsx", WorkbookFormat.OpenXml), ("xlsb", WorkbookFormat.Binary), ("xls", WorkbookFormat.Excel97) })
                        File.WriteAllBytes(Path.Combine(folder, "ax-forms." + extension), book.ToArray(format));
                    sheet.AddEmbedded("some words"u8.ToArray(), "note.txt", 20, 100);
                    foreach (var (extension, format) in new[] { ("xlsx", WorkbookFormat.OpenXml), ("xlsb", WorkbookFormat.Binary), ("xls", WorkbookFormat.Excel97) })
                        File.WriteAllBytes(Path.Combine(folder, "ax-file." + extension), book.ToArray(format));
                }
                return 0;
            case "show" when words is [_, var folder]:
                ActiveXSteps.Show(folder);
                return 0;
            case "ask" when OperatingSystem.IsWindows():
                return Ask(files, options.Contains("--formats"));
            default:
                Console.Error.WriteLine(Help);
                return 2;
        }
    }

    static int List(List<string> files, bool all)
    {
        var (books, controls, unknown) = (0, 0, 0);
        foreach (var file in files)
        {
            try
            {
                using var book = Workbook.Open(File.ReadAllBytes(file));
                books++;
                var lines = book.Sheets.SelectMany(s => ActiveXControl.On(s).Select(d => (Sheet: s, Drawing: d))).ToList();
                Console.WriteLine($"{Path.GetFileName(file)}: {lines.Count} controls");
                foreach (var (sheet, drawing) in lines)
                {
                    var active = drawing.ActiveX!;
                    controls++;
                    if (active.Kind == FreeSlate.Vba.VbaControlKind.Other)
                        unknown++;
                    Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"  [{sheet.Name}] {drawing.Name} {active.ProgramId}{(active.ProgramId.Length == 0 ? active.ClassId : "")} at {drawing.Left:0.#},{drawing.Top:0.#} {drawing.Width:0.#} by {drawing.Height:0.#} {drawing.Placement}{(drawing.Hidden ? " hidden" : "")}"
                        + $"{(active.LinkedCell.Length > 0 ? " cell " + active.LinkedCell : "")}{(active.InputRange.Length > 0 ? " entries " + active.InputRange : "")} \"{active.Caption}\" = {active.Value ?? "nothing"} picture {drawing.Picture?.Length ?? 0}"));
                    if (all)
                        Console.WriteLine("    " + string.Join(' ', active.PropertyNames.Select(p => active[p] is var value && value is int number ? $"{p}={number:X}" : $"{p}={value}")));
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

    /// <summary>
    /// The pictures Excel kept of controls beside those the engine makes of what the controls say: a window with one and with the other, and how
    /// many of the tiles over the controls look the same.
    /// </summary>
    static int Looks(List<string> files, string? folder)
    {
        var (all, tiles, right) = (0, 0, 0);
        var kinds = new SortedDictionary<string, (int Controls, int Tiles, int Right)>(StringComparer.Ordinal);
        foreach (var file in files)
        {
            using var book = Workbook.Open(File.ReadAllBytes(file));
            foreach (var sheet in book.Sheets)
            {
                var left = sheet.Drawings.Where(d => d is { Hidden: false, Picture: not null, ActiveX.Kind: not FreeSlate.Vba.VbaControlKind.Other }).ToList();
                for (var turn = 1; left.Count > 0; turn++)
                {
                    var window = new SheetWindow(sheet, ViewCheck.Width, ViewCheck.Height) { Zoom = 100, ShowSelection = false };
                    window.ScrollTo(left[0].Cells.Row, left[0].Cells.Column);
                    var places = left.Select(d => (Drawing: d, Place: window.Bounds(d))).Where(p => p.Drawing == left[0] || p.Place is { X: > 0, Y: > 0, Right: < ViewCheck.Width, Bottom: < ViewCheck.Height }).ToList();
                    left.RemoveAll(d => places.Exists(p => p.Drawing == d));
                    var before = SkiaScene.Png(window.Paint());
                    foreach (var (drawing, _) in places)
                        drawing.ActiveX!.Draw();
                    window = new SheetWindow(sheet, ViewCheck.Width, ViewCheck.Height) { Zoom = 100, ShowSelection = false };
                    window.ScrollTo(places[0].Drawing.Cells.Row, places[0].Drawing.Cells.Column);
                    var after = SkiaScene.Png(window.Paint());
                    foreach (var (drawing, place) in places)
                    {
                        if (place == null)
                            continue;
                        var (count, same, _) = ViewCheck.Compare(ViewCheck.Gray(before), ViewCheck.Gray(after), [place.Value]);
                        (all, tiles, right) = (all + 1, tiles + count, right + same);
                        var kind = drawing.ActiveX!.Kind.ToString();
                        var known = kinds.GetValueOrDefault(kind);
                        kinds[kind] = (known.Controls + 1, known.Tiles + count, known.Right + same);
                        if (same < count)
                            Console.WriteLine($"  {Path.GetFileName(file)} [{sheet.Name}] {drawing.Name} {kind}: {same} of {count}");
                    }
                    if (folder != null)
                    {
                        Directory.CreateDirectory(folder);
                        File.WriteAllBytes(Path.Combine(folder, $"{Path.GetFileName(file)}-{sheet.Index + 1}-{turn}-excel.png"), before);
                        File.WriteAllBytes(Path.Combine(folder, $"{Path.GetFileName(file)}-{sheet.Index + 1}-{turn}-engine.png"), after);
                    }
                }
            }
        }
        foreach (var (kind, (controls, count, same)) in kinds)
            Console.WriteLine($"{kind}: {controls} controls, {same} of {count} tiles");
        Console.WriteLine($"activex looks: {all} controls, {right} of {tiles} tiles as in the picture Excel kept");
        return 0;
    }

    /// <summary>Whether Excel may be asked about a file: not about one with macros, nor about one the engine cannot tell that of. That the session forbids macros to run is no reason to open them.</summary>
    static bool IsFree(string file)
    {
        try
        {
            using var book = Workbook.Open(File.ReadAllBytes(file), file.Contains("secret", StringComparison.Ordinal) ? "abc" : null);
            if (book.Macros == null)
                return true;
            Console.WriteLine($"{Path.GetFileName(file)}: has macros, not asked");
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException or IOException)
        {
            Console.WriteLine($"{Path.GetFileName(file)}: not asked: {e.Message}");
        }
        return false;
    }

    [SupportedOSPlatform("windows")]
    static int Ask(List<string> files, bool all)
    {
        files = files.FindAll(IsFree);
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
                    failed += excel.Step(() => Look(excel, Path.GetFullPath(file), all));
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
    static int Look(ExcelSession excel, string file, bool all)
    {
        dynamic book = excel.Open(file, file.Contains("secret", StringComparison.Ordinal) ? "abc" : null);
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
            if (all)
            {
                Save(book, file + ".excel.xlsb", 50);
                Save(book, file + ".excel.xls", 56);
                Save(book, file + ".secret.excel.xls", 56, "abc");
            }
            return repaired == null ? 0 : 1;
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    [SupportedOSPlatform("windows")]
    static void Save(dynamic book, string to, int format, string? password = null)
    {
        File.Delete(to);
        ExcelSession.Call((object)book, "SaveAs", password == null ? [("Filename", to), ("FileFormat", format)] : [("Filename", to), ("FileFormat", format), ("Password", password)]);
    }
}
