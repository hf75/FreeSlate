using System.Text.Json;
using FreeSlate;
using FreeSlate.Ocr;
using FreeSlate.Skia;

// Text in pictures: the pages that need it, what a recognizer sees, what it says, and what the session makes of it.
static class ReadingCheck
{
    /// <summary>A word that a test already knows. Its area has two corners or four, in points of the page.</summary>
    internal sealed record Word(string Text,double[] Area,double Confidence = 1);

    // Says what the test wants, and keeps what it has been shown.
    sealed class Known(Word[][] lines) : IPdfTextRecognizer
    {
        public IReadOnlyList<PdfRecognizedLine> Recognize(PdfScan scan,CancellationToken token)
        {
            Seen.Add(new { scan.Width,scan.Height,Resolution = Math.Round(scan.Resolution,3),scan.Languages });
            return Lines(lines,scan.Resolution/72);
        }

        internal readonly List<object> Seen = [];
    }

    static readonly Lazy<TextRecognizer> Real = new(() => new());
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string,TextRecognizer> Others = new();
    [ThreadStatic] static object? read;

    /// <summary>What the last step has read.</summary>
    internal static object? Read { get => read; set => read = value; }

    static PdfRecognizedLine[] Lines(Word[][] lines,double scale) => [.. lines.Select(l => new PdfRecognizedLine([.. l.Select(w => new PdfRecognizedWord(w.Text,Area(w.Area,scale)) { Confidence = w.Confidence })]))];

    static PdfQuad Area(double[] a,double scale)
    {
        var p = a.Select(v => v*scale).ToArray();
        return p.Length == 4 ? PdfQuad.Of(new(p[0],p[1],p[2]-p[0],p[3]-p[1])) : new PdfQuad(new(p[0],p[1]),new(p[2],p[3]),new(p[4],p[5]),new(p[6],p[7]));
    }

    static object Shown(PdfRecognizedPage page) => new
    {
        page.Page,Lines = page.Lines.Select(l => new
        {
            l.Text,Confidence = Math.Round(l.Confidence,3),Words = l.Words.Select(w => new
            {
                w.Text,Confidence = Math.Round(w.Confidence,3),
                Area = new[] { w.Area.TopLeft,w.Area.TopRight,w.Area.BottomLeft,w.Area.BottomRight }.SelectMany(p => new[] { Math.Round(p.X,2),Math.Round(p.Y,2) })
            })
        })
    };

    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        switch (step.Do)
        {
            case "recognize":
                var options = (step.Recognition ?? new()) with { Pages = step.Pages ?? [] };
                if (step.By == 1) options = options with { Picture = (page,resolution) => session.Document.DrawScan(page,resolution) };
                var known = step.Lines == null ? null : new Known(step.Lines);
                // Another network is the folder it is in.
                var pages = session.RecognizeText(known ?? (IPdfTextRecognizer)(step.File == null ? Real.Value : Others.GetOrAdd(step.File,f => TextRecognizer.Open(f))),options);
                Read = new { Pages = pages.Select(Shown).ToArray(),known?.Seen };
                break;
            case "recognized": session.SetRecognizedText(step.At,Lines(step.Lines ?? [],1)); break;
            case "straighten": Read = session.StraightenScans(step.Pages,step.Turn == 0 ? 10 : step.Turn).Select(p => new { p.Page,p.Angle }).ToArray(); break;
            default: return false;
        }
        return true;
    }

    /// <summary>The pages of a document that are scans.</summary>
    internal static int Scans(PdfDocument document)
    {
        Console.WriteLine(JsonSerializer.Serialize(document.ScannedPages()));
        return 0;
    }

    /// <summary>The picture that a recognizer gets.</summary>
    internal static int Scan(string[] args)
    {
        using var document = PdfDocument.Open(args[1]);
        double resolution = args.Length > 4 ? double.Parse(args[4],System.Globalization.CultureInfo.InvariantCulture) : 0;
        var scan = args.Contains("--drawn") ? document.DrawScan(int.Parse(args[2]),resolution) : document.Scan(int.Parse(args[2]),resolution);
        using var bitmap = new SkiaSharp.SKBitmap(scan.Width,scan.Height,SkiaSharp.SKColorType.Rgba8888,SkiaSharp.SKAlphaType.Opaque);
        var pixels = new byte[4*scan.Width*scan.Height];
        for (int i = 0, from = 0; i < pixels.Length; i += 4, from += 3) (pixels[i],pixels[i+1],pixels[i+2],pixels[i+3]) = (scan.Pixels[from],scan.Pixels[from+1],scan.Pixels[from+2],255);
        System.Runtime.InteropServices.Marshal.Copy(pixels,0,bitmap.GetPixels(),pixels.Length);
        using var image = SkiaSharp.SKImage.FromBitmap(bitmap);
        using var data = image.Encode(SkiaSharp.SKEncodedImageFormat.Png,100);
        File.WriteAllBytes(args[3],data.ToArray());
        Console.WriteLine(JsonSerializer.Serialize(new { scan.Width,scan.Height,scan.Resolution,scan.Languages }));
        return 0;
    }

    /// <summary>What the recognizer reads on pages, and how long it takes.</summary>
    internal static int Text(string[] args)
    {
        using var document = PdfDocument.Open(args[1]);
        foreach (int page in args.Length > 2 ? args[2..].Select(int.Parse) : document.ScannedPages())
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            var scan = document.Scan(page);
            long seen = watch.ElapsedMilliseconds;
            var lines = Real.Value.Recognize(scan);
            Console.WriteLine($"== {page}: {scan.Width} x {scan.Height}, {scan.Resolution:0.#} ppi, {seen} ms, {lines.Count} lines in {watch.ElapsedMilliseconds-seen} ms");
            foreach (var line in lines) Console.WriteLine(line.Text);
        }
        return 0;
    }
}
