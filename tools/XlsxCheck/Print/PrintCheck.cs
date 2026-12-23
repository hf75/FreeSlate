using System.Diagnostics;
using System.Globalization;
using Fidelity.Compare;
using FreeSlate;
using FreeSlate.Skia;
using XlsxCheck.Checks;

namespace XlsxCheck.Print;

/// <summary>
/// Prints workbooks with the engine as Excel prints them (PdfExport.FromXlsx) and holds the pages against the PDF Excel
/// exported of them (print-reference): the number of pages, their sizes, then their pixels, both rasterized by Windows'
/// own PDF renderer at three times 144 dpi, brought down to 144 dpi and compared as the fidelity tool compares slides
/// (the share of ink pixels that match within a pixel). Our PDF and the pictures lie beside Excel's in
/// artifacts/xlsx/&lt;workbook&gt;/print; the results go into the run's baseline (runs/print.tsv) and are held against the
/// regression list next to this file.
/// </summary>
public static class PrintCheck
{
    /// <summary>The folder of the corpus that holds the print probes, one rule each.</summary>
    public const string Probes = "print/";

    const double Scale = 1.5;

    static string Script => Path.Combine(Repo.Root, "tools", "Fidelity", "Word", "rasterize-pdf.ps1");

    /// <summary>The regression list: workbooks with the pages and the lowest page score they print at, kept with the tool.</summary>
    static string Regression => Path.Combine(Repo.Root, "tools", "XlsxCheck", "Print", "regression.tsv");

    /// <summary>The language of the Excel that made the references: what cells show depends on it.</summary>
    static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("de-DE");

    public static int Run(List<string> names, bool list, bool keep)
    {
        var results = new Dictionary<string, string>(StringComparer.Ordinal);
        var scores = new List<double>();
        var (same, counted) = (0, 0);
        foreach (var name in names)
        {
            var reference = PrintReference.PdfOf(name);
            var info = PrintReference.Load(name);
            // The reference keeps the local time Excel printed at, without a zone.
            DateTime? printed = info?.Made is { } made && DateTime.TryParse(made, CultureInfo.InvariantCulture, DateTimeStyles.None, out var time)
                ? time : null;
            if (!File.Exists(reference))
            {
                if (info?.Result == "nothing")
                {
                    // Excel printed nothing: neither may we.
                    var pages = XlsxConverter.ToScenes(Repo.File(name), Repo.Password(name), Culture, printed: printed).Count;
                    results[name] = pages == 0 ? "ok 0/0" : $"pages 0/{pages}";
                    Console.WriteLine($"  {name,-48} {results[name]}");
                }
                else if (list)
                    Console.WriteLine($"  {name}: no reference");
                continue;
            }
            var folder = PrintReference.Folder(name);
            var ours = Path.Combine(folder, "ours.pdf");
            var watch = Stopwatch.StartNew();
            try
            {
                using var stream = File.Create(ours);
                PdfExport.FromXlsx(Repo.File(name), stream, Repo.Password(name), Culture, printed: printed);
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                results[name] = $"error {e.GetType().Name}: {e.Message.Split('\n')[0]}";
                Console.WriteLine($"  {name,-48} {results[name]}");
                continue;
            }
            var excelPages = Rasterize(reference, Path.Combine(folder, "excel-png"), null);
            var ourPages = Rasterize(ours, Path.Combine(folder, "ours-png"), excelPages);
            var pageScores = new List<double>();
            var sizes = true;
            for (var i = 0; i < Math.Min(excelPages.Count, ourPages.Count); i++)
            {
                var (excel, our) = (excelPages[i], ourPages[i]);
                sizes &= Math.Abs(excel.Width - our.Width) <= 1 && Math.Abs(excel.Height - our.Height) <= 1;
                pageScores.Add(ImageCompare.Compare(excel.Path, our.Path, Path.Combine(folder, $"diff-{i + 1:000}.png")).Score);
            }
            // A page Excel prints that we do not, or the other way round, scores nothing.
            for (var i = pageScores.Count; i < Math.Max(excelPages.Count, ourPages.Count); i++)
                pageScores.Add(0);
            var mean = pageScores.Count == 0 ? 1 : pageScores.Average();
            var low = pageScores.Count == 0 ? 1 : pageScores.Min();
            scores.Add(mean);
            counted++;
            var pagesMatch = excelPages.Count == ourPages.Count;
            if (pagesMatch && sizes)
                same++;
            var line = string.Create(CultureInfo.InvariantCulture,
                $"{(pagesMatch && sizes ? "ok" : "pages")} {excelPages.Count}/{ourPages.Count} sizes {(sizes ? "same" : "differ")} mean {mean:0.0000} low {low:0.0000}");
            results[name] = line;
            Console.WriteLine($"  {name,-48} {line}  ({watch.ElapsedMilliseconds} ms)");
            if (list)
            {
                for (var i = 0; i < pageScores.Count; i++)
                {
                    if (pageScores[i] < 0.98)
                        Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"      page {i + 1}: {pageScores[i]:0.0000}"));
                }
            }
            if (!keep)
            {
                Directory.Delete(Path.Combine(folder, "excel-png"), true);
                Directory.Delete(Path.Combine(folder, "ours-png"), true);
            }
        }
        Console.WriteLine(string.Create(CultureInfo.InvariantCulture,
            $"print: {counted} workbooks compared, {same} with Excel's pages and sizes, mean score {(scores.Count == 0 ? 0 : scores.Average()):0.0000}"));
        Baseline.Update("print", results);
        return Regressions(results);
    }

    /// <summary>The workbooks of the regression list that print worse than it says: other pages or a lower lowest score.</summary>
    static int Regressions(Dictionary<string, string> results)
    {
        if (!File.Exists(Regression))
            return 0;
        var worse = 0;
        foreach (var line in File.ReadLines(Regression))
        {
            var parts = line.Split('\t');
            if (line.StartsWith('#') || parts.Length < 3 || !results.TryGetValue(parts[0], out var now))
                continue;
            var words = now.Split(' ');
            var nowPages = words.Length > 1 ? words[1] : "";
            var nowLow = words.Length > 7 && double.TryParse(words[7], NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 1;
            if (nowPages != parts[1] || nowLow < double.Parse(parts[2], CultureInfo.InvariantCulture) - 0.002)
            {
                worse++;
                Console.WriteLine($"  REGRESSION {parts[0]}: the list says pages {parts[1]}, low {parts[2]}; now {now}");
            }
        }
        return worse == 0 ? 0 : 1;
    }

    /// <summary>A rasterized page: its file, and its size as the PDF's page box gives it.</summary>
    internal sealed record Page(string Path, int Width, int Height);

    /// <summary>
    /// Rasterizes a PDF's pages to page-001.png … with Windows' PDF renderer, in page order. Our pages are brought onto
    /// the pixels of Excel's (<paramref name="excel"/>) where their sizes agree, so that the comparison never resizes them.
    /// </summary>
    internal static List<Page> Rasterize(string pdf, string folder, List<Page>? excel)
    {
        if (Directory.Exists(folder))
            Directory.Delete(folder, true);
        Directory.CreateDirectory(folder);
        var info = new ProcessStartInfo("powershell.exe")
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };
        foreach (var arg in new[]
                 {
                     "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", Script,
                     "-Pdf", Path.GetFullPath(pdf), "-Out", Path.GetFullPath(folder), "-Scale", (Scale * Supersample).ToString(CultureInfo.InvariantCulture),
                 })
        {
            info.ArgumentList.Add(arg);
        }
        using var process = Process.Start(info)!;
        var output = process.StandardOutput.ReadToEndAsync();
        var error = process.StandardError.ReadToEndAsync();
        if (!process.WaitForExit(300_000))
        {
            process.Kill(entireProcessTree: true);
            throw new TimeoutException($"Rasterizing {pdf} took too long.");
        }
        if (process.ExitCode != 0)
            throw new InvalidOperationException($"Rasterizing {pdf} failed: {error.Result.Trim().Split('\n')[0]}");
        _ = output.Result;
        var pages = new List<Page>();
        foreach (var png in Directory.GetFiles(folder, "page-*.png").Order(StringComparer.Ordinal))
        {
            var target = excel is not null && pages.Count < excel.Count ? excel[pages.Count] : null;
            pages.Add(Downsample(png, target));
        }
        return pages;
    }

    /// <summary>
    /// A page rasterized at three times the resolution brought down to it, each pixel the mean of what it covers:
    /// renderers place glyphs at a few steps between pixels, so positions a fiftieth of a pixel apart can move a glyph by
    /// a quarter, and at three times the resolution that is a twelfth. Our pages are stretched as Excel's PDF stretches
    /// its own: it lays a page out in pixels of 600 dpi and maps n of them onto the width (and height) of n + 1, so that
    /// everything stands up to a pixel further from the top left than its pixels say (fitted on the gridlines of all the
    /// page probes of tests/corpus/xlsx/print: 1.000208 across and 1.000138 down an A4 page upright, the other way round
    /// across; 4961 / 4960 and 7016 / 7015). That belongs to the measurement, not to the pages.
    /// </summary>
    static Page Downsample(string png, Page? excel)
    {
        using var source = SkiaSharp.SKBitmap.Decode(png);
        using var converted = source.Copy(SkiaSharp.SKColorType.Rgba8888);
        var (width, height) = (source.Width / Supersample, source.Height / Supersample);
        var page = new Page(png, width, height);
        // Ours where the page is Excel's: Excel's pixels, and its stretch, from the page in printer pixels (points times
        // 600 / 72). Our PDF writer rounds a page's box up to a 300th of an inch, a pixel wider than Excel's for A4.
        var (stretchX, stretchY) = (1.0, 1.0);
        if (excel is not null && Math.Abs(excel.Width - width) <= 2 && Math.Abs(excel.Height - height) <= 2)
        {
            (width, height) = (excel.Width, excel.Height);
            var (devicesWide, devicesHigh) = (Math.Round(width / Scale * 0.75 / 0.12), Math.Round(height / Scale * 0.75 / 0.12));
            (stretchX, stretchY) = (devicesWide / (devicesWide - 1), devicesHigh / (devicesHigh - 1));
        }
        var columns = Weights(width, source.Width, Supersample / stretchX);
        var rows = Weights(height, source.Height, Supersample / stretchY);
        var input = converted.GetPixelSpan();
        var stride = converted.RowBytes;
        var output = new byte[width * height * 4];
        for (var y = 0; y < height; y++)
        {
            for (var x = 0; x < width; x++)
            {
                double r = 0, g = 0, b = 0, covered = 0;
                foreach (var (sy, wy) in rows[y])
                {
                    foreach (var (sx, wx) in columns[x])
                    {
                        var i = sy * stride + sx * 4;
                        var w = wx * wy;
                        r += input[i] * w;
                        g += input[i + 1] * w;
                        b += input[i + 2] * w;
                        covered += w;
                    }
                }
                // What lies beyond the raster is the white of the paper.
                var white = 255 * (1 - covered);
                var o = (y * width + x) * 4;
                output[o] = (byte)Math.Clamp(Math.Round(r + white), 0, 255);
                output[o + 1] = (byte)Math.Clamp(Math.Round(g + white), 0, 255);
                output[o + 2] = (byte)Math.Clamp(Math.Round(b + white), 0, 255);
                output[o + 3] = 255;
            }
        }
        using var target = new SkiaSharp.SKBitmap(width, height, SkiaSharp.SKColorType.Rgba8888, SkiaSharp.SKAlphaType.Premul);
        System.Runtime.InteropServices.Marshal.Copy(output, 0, target.GetPixels(), output.Length);
        using var image = SkiaSharp.SKImage.FromBitmap(target);
        using var data = image.Encode(SkiaSharp.SKEncodedImageFormat.Png, 100);
        using (var file = File.Create(png))
            data.SaveTo(file);
        return page;
    }

    /// <summary>For each pixel of the target, the source pixels it covers and how much of it each covers, a target pixel being so many source pixels wide.</summary>
    static (int Index, double Weight)[][] Weights(int targets, int sources, double step)
    {
        var weights = new (int, double)[targets][];
        for (var t = 0; t < targets; t++)
        {
            double from = t * step, to = (t + 1) * step;
            var list = new List<(int, double)>(4);
            for (var s = (int)Math.Floor(from); s < to && s < sources; s++)
            {
                var overlap = Math.Min(to, s + 1) - Math.Max(from, s);
                if (overlap > 0)
                    list.Add((s, overlap / step));
            }
            weights[t] = [.. list];
        }
        return weights;
    }

    const int Supersample = 3;
}
