using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using Fidelity.Compare;
using FreeSlate;
using FreeSlate.Xlsx;
using SkiaSharp;
using XlsxCheck.Excel;
using XlsxCheck.Print;
using XlsxCheck.View;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// Excel's window and Excel's print of the engine's .xls beside those of the .xls Excel saved of the same workbook. Without
/// names the probes and every third of the other workbooks are looked at. The pictures land under artifacts/xlsdraw/shots.
/// </summary>
[SupportedOSPlatform("windows")]
static class DrawPictures
{
    /// <summary>The most sheets of a workbook that are looked at, and the most pages of one that are printed.</summary>
    const int Sheets = 3, Pages = 4;

    static string Place(string name, string file) => Path.Combine(DrawTruth.Folder, "shots", name.Replace('/', '~'), file);

    public static int Run(List<string> filters, bool print)
    {
        var all = DrawTruth.Books(filters).Where(n => File.Exists(DrawTruth.ExcelOf(n)) && File.Exists(DrawTruth.OursOf(n)) && !File.Exists(DrawTruth.OursOf(n) + ".failed")).ToList();
        var names = filters.Count > 0 ? all : [.. all.Where(n => n.StartsWith("probes/", StringComparison.Ordinal)), .. all.Where(n => !n.StartsWith("probes/", StringComparison.Ordinal)).Where((_, i) => i % 3 == 0)];
        var failed = 0;
        ViewReference.CountPixels();
        for (var next = 0; next < names.Count;)
        {
            using var turn = new ExcelTurn();
            if (!turn.WaitOne(TimeSpan.FromMinutes(40)))
            {
                Console.Error.WriteLine("xlsdraw: other runs have held Excel for 40 minutes; try again.");
                return 1;
            }
            var held = System.Diagnostics.Stopwatch.StartNew();
            ExcelSession? excel = null;
            try
            {
                for (; next < names.Count && held.Elapsed < TimeSpan.FromSeconds(150); next++)
                {
                    var name = names[next];
                    try
                    {
                        excel ??= Session();
                        var session = excel;
                        var places = Places(name);
                        Directory.CreateDirectory(Path.GetDirectoryName(Place(name, "x"))!);
                        session.Step(() => Shoot(session, name, DrawTruth.ExcelOf(name), "excel", places, print));
                        session.Step(() => Shoot(session, name, DrawTruth.OursOf(name), "ours", places, print));
                    }
                    catch (Exception e) when (e is COMException or IOException or InvalidOperationException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or System.Reflection.TargetInvocationException)
                    {
                        failed++;
                        Console.WriteLine($"  {name}: failed: {(e.InnerException ?? e).Message}");
                        excel?.Dispose();
                        excel = null;
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        Console.WriteLine($"xlsdraw shoot: {names.Count - failed} of {names.Count} workbooks");
        return Compare(names, print);

        static ExcelSession Session()
        {
            var session = new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
            session.Application.ScreenUpdating = true;
            return session;
        }
    }

    /// <summary>The sheets with something to see beside their cells, and the cell the first of it lies in.</summary>
    static List<(int Sheet, int Row, int Column)> Places(string name)
    {
        using var book = Workbook.Open(File.ReadAllBytes(DrawTruth.ExcelOf(name)));
        var result = new List<(int, int, int)>();
        for (var i = 0; i < book.Sheets.Count && result.Count < Sheets; i++)
        {
            var sheet = book.Sheets[i];
            if (sheet.Visibility != SheetVisibility.Visible)
                continue;
            if (sheet.Drawings.FirstOrDefault(d => !d.Hidden) is { } first)
                result.Add((i + 1, first.Cells.Row + 1, first.Cells.Column + 1));
            else if (sheet.Notes.FirstOrDefault(n => n.Visible) is { } note)
                result.Add((i + 1, note.Cell.Row + 1, note.Cell.Column + 1));
        }
        return result;
    }

    static int Shoot(ExcelSession excel, string name, string file, string kind, List<(int Sheet, int Row, int Column)> places, bool print)
    {
        const int Worksheet = -4167;
        dynamic book = excel.Open(file, null);
        dynamic window = book.Windows[1];
        var handle = new IntPtr((int)window.Hwnd);
        try
        {
            window.WindowState = -4143; // xlNormal
            ViewReference.PutAside(handle);
            foreach (var (at, row, column) in places)
            {
                dynamic sheet = book.Sheets[at];
                sheet.Activate();
                var cells = (int)sheet.Type == Worksheet;
                if (cells)
                {
                    window.Zoom = 100;
                    if (!(bool)window.FreezePanes && !(bool)window.Split)
                    {
                        window.ScrollRow = row;
                        window.ScrollColumn = column;
                    }
                }
                Thread.Sleep(250);
                using var picture = ViewReference.Cells(handle, cells && (bool)sheet.DisplayRightToLeft, null);
                using var to = File.Create(Place(name, $"{at}-{kind}.png"));
                picture.Encode(to, SKEncodedImageFormat.Png, 100);
            }
            if (print && places.Count > 0)
            {
                // Only the sheets that have something: the others are the business of other checks.
                ((dynamic)book.Sheets[places[0].Sheet]).Activate();
                ((dynamic)book.ActiveSheet).ExportAsFixedFormat(Type: 0, Filename: Path.GetFullPath(Place(name, kind + ".pdf")), Quality: 0, IncludeDocProperties: false, IgnorePrintAreas: false, From: 1, To: Pages, OpenAfterPublish: false);
            }
        }
        finally
        {
            ViewReference.Hide(handle);
            ExcelSession.Close(book);
        }
        return 0;
    }

    static int Compare(List<string> names, bool print)
    {
        var (tiles, right, windows, alike) = (0, 0, 0, 0);
        var lines = new List<(double Share, string Line)>();
        var scores = new List<double>();
        foreach (var name in names)
        {
            var folder = Path.GetDirectoryName(Place(name, "x"))!;
            if (!Directory.Exists(folder))
                continue;
            foreach (var excel in Directory.GetFiles(folder, "*-excel.png"))
            {
                var ours = excel.Replace("-excel.png", "-ours.png", StringComparison.Ordinal);
                if (!File.Exists(ours))
                    continue;
                var (count, fits, off) = ViewCheck.Compare(ViewCheck.Gray(File.ReadAllBytes(excel)), ViewCheck.Gray(File.ReadAllBytes(ours)));
                (tiles, right, windows) = (tiles + count, right + fits, windows + 1);
                if (fits == count)
                    alike++;
                else
                    lines.Add((1 - (double)fits / count, $"{name} {Path.GetFileName(excel)[..^10]}: {fits} of {count} tiles; {string.Join(", ", off.Take(4))}"));
            }
            if (print && File.Exists(Path.Combine(folder, "excel.pdf")) && File.Exists(Path.Combine(folder, "ours.pdf")))
            {
                try
                {
                    var (theirs, mine) = (PrintCheck.Rasterize(Path.Combine(folder, "excel.pdf"), Path.Combine(folder, "excel-pages"), null), PrintCheck.Rasterize(Path.Combine(folder, "ours.pdf"), Path.Combine(folder, "ours-pages"), null));
                    var worst = theirs.Count == mine.Count ? 1.0 : 0;
                    for (var i = 0; i < Math.Min(theirs.Count, mine.Count); i++)
                        worst = Math.Min(worst, ImageCompare.Compare(theirs[i].Path, mine[i].Path, Path.Combine(folder, $"diff-{i + 1}.png")).Score);
                    scores.Add(worst);
                    if (worst < 0.98)
                        lines.Add((1 - worst, string.Create(CultureInfo.InvariantCulture, $"{name} print: {mine.Count} pages for {theirs.Count}, {worst:0.000}")));
                }
                catch (Exception e) when (e is InvalidOperationException or TimeoutException or IOException)
                {
                    Console.WriteLine($"  {name}: {e.Message}");
                }
            }
        }
        foreach (var (_, line) in lines.OrderByDescending(l => l.Share))
            Console.WriteLine("  " + line);
        Console.WriteLine($"xlsdraw shoot: {windows} windows, {alike} alike in every tile, {right} of {tiles} tiles"
            + (scores.Count > 0 ? string.Create(CultureInfo.InvariantCulture, $"; {scores.Count} prints, {scores.Count(s => s >= 0.98)} with every page at 0.98 or better, {scores.Average():0.000} on average") : ""));
        return 0;
    }
}
