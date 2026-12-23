using FreeSlate.Skia;
using FreeSlate.Vba;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.Vba;

/// <summary>
/// Holds the dialogs the engine draws against pictures of Excel's (dialogs-try with looks.bas and the folder this one names), pixel by pixel after a little blurring, so that the
/// smoothing of letters counts less than where they stand.
/// </summary>
public sealed class DialogsCommand : ICheckCommand
{
    public string Name => "dialogs";

    public string Help => "dialogs [function]… [--keep] [--folder]            the dialogs of questions/dialogs/looks.bas as the engine draws them against pictures of Excel's";

    static string Folder => Path.Combine(Repo.ArtifactsOf("dialogs"), "looks");

    internal static string Questions => Path.Combine(Path.GetDirectoryName(VbaQuestions.Folder)!, "dialogs", "looks.bas");

    public int Run(List<string> words, List<string> options)
    {
        if (options.Contains("--folder"))
        {
            Console.WriteLine(Folder);
            return 0;
        }
        if (!Directory.Exists(Folder))
        {
            Console.WriteLine("dialogs: no pictures of Excel's; make them with dialogs-try <looks.bas> <the folder --folder tells>");
            return 1;
        }
        var results = new Dictionary<string, string>(StringComparer.Ordinal);
        var (all, sum, close) = (0, 0.0, 0);
        foreach (var (name, png) in Pictures(words))
        {
            var file = Path.Combine(Folder, name + ".png");
            if (!File.Exists(file))
            {
                Console.WriteLine($"  {name}: no picture of Excel's");
                continue;
            }
            using var excel = SKBitmap.Decode(File.ReadAllBytes(file));
            using var ours = SKBitmap.Decode(png);
            if (options.Contains("--keep"))
                File.WriteAllBytes(Path.Combine(Folder, name + ".ours.png"), png);
            if ((excel.Width, excel.Height) != (ours.Width, ours.Height))
            {
                results[name] = "off\tother size";
                Console.WriteLine($"  {name}: {ours.Width} x {ours.Height}, Excel {excel.Width} x {excel.Height}");
                continue;
            }
            var (mean, off) = Compare(excel, ours);
            (all, sum, close) = (all + 1, sum + mean, close + (mean < 2 ? 1 : 0));
            results[name] = $"{(mean < 2 ? "ok" : "off")}\t{mean:0.0}\t{100 * off:0.0} %";
            Console.WriteLine($"  {name,-40} mean difference {mean:0.00} of 255, {100 * off:0.00} % of the pixels far off");
        }
        Console.WriteLine($"dialogs: {all} pictures, mean difference {sum / Math.Max(1, all):0.00} of 255, {close} below 2");
        if (words.Count == 0)
            Baseline.Update("dialogs", results);
        return 0;
    }

    /// <summary>The pictures the engine makes of the dialogs that are open after each function, named as those of Excel.</summary>
    internal static IEnumerable<(string Name, byte[] Png)> Pictures(List<string> functions)
    {
        var file = VbaQuestions.Read(Questions);
        foreach (var (module, function) in file.Functions)
        {
            if (functions.Count > 0 && !functions.Contains(function))
                continue;
            var book = new MacroWorkbook(DialogHands.ForEngine(file.Modules), new DateTime(2026, 12, 23, 12, 0, 0));
            string? failed = null;
            try
            {
                book.Run(module + "." + function);
            }
            catch (Exception e) when (e is VbaException or InvalidOperationException or NotSupportedException)
            {
                failed = e.Message + (e is VbaException at ? $" at {(at.Places.Count > 0 ? at.Places[0] : "")}" : "");
            }
            if (failed != null)
                Console.WriteLine($"  {function}: {failed}");
            foreach (var window in book.Surroundings.Hands.Windows)
            {
                yield return ($"{function}-{string.Concat(window.Title.Where(char.IsLetterOrDigit))}", SkiaScene.Png(window.Render()));
                if (window.List is { } list)
                    yield return ($"{function}-F3MdcPopup16e60000", SkiaScene.Png(list.Render()));
            }
        }
    }

    /// <summary>The mean difference of all pixels in brightness, and the share of those that differ by more than a quarter of it.</summary>
    static (double Mean, double Off) Compare(SKBitmap excel, SKBitmap ours)
    {
        var (a, b) = (Gray(excel), Gray(ours));
        var (sum, off) = (0.0, 0);
        for (var i = 0; i < a.Length; i++)
        {
            var difference = Math.Abs(a[i] - b[i]);
            sum += difference;
            if (difference > 64)
                off++;
        }
        return (sum / a.Length, (double)off / a.Length);
    }

    static float[] Gray(SKBitmap picture)
    {
        var gray = new float[picture.Width * picture.Height];
        for (var y = 0; y < picture.Height; y++)
        {
            for (var x = 0; x < picture.Width; x++)
            {
                var color = picture.GetPixel(x, y);
                gray[y * picture.Width + x] = 0.114f * color.Blue + 0.587f * color.Green + 0.299f * color.Red;
            }
        }
        return Blurred(Blurred(gray, 1), picture.Width);

        static float[] Blurred(float[] from, int step)
        {
            var to = new float[from.Length];
            for (var i = 0; i < from.Length; i++)
                to[i] = 0.58f * from[i] + 0.21f * (from[Math.Max(0, i - step)] + from[Math.Min(from.Length - 1, i + step)]);
            return to;
        }
    }
}
