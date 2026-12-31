using System.Globalization;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>Steps that look at pages as pictures: the colors in some places, the lines met on a way.</summary>
public abstract class PaintSteps : SmallSteps
{
    /// <summary>The pages of a file, by the ending of its name.</summary>
    protected static IReadOnlyList<PageScene> Pages(string kind, byte[] file)
    {
        if (IsBook(kind))
        {
            using var book = Workbook.Open(file);
            return book.Pages();
        }
        if (IsText(kind))
        {
            using var document = WordDocument.Open(file);
            var pages = document.Scenes().Count;
            // A text draws its pages when each is asked for.
            return [.. Enumerable.Range(0, pages).Select(document.Scene)];
        }
        using var deck = PresentationDocument.Open(file);
        return deck.Scenes();
    }

    /// <summary>A picture of two by two squares, red and green above blue and yellow, with sixteen dots each.</summary>
    protected static byte[] Quarters()
    {
        using var bitmap = new SKBitmap(32, 32);
        for (var y = 0; y < 32; y++)
        {
            for (var x = 0; x < 32; x++)
                bitmap.SetPixel(x, y, (x < 16, y < 16) switch { (true, true) => SKColors.Red, (false, true) => SKColors.Lime, (true, false) => SKColors.Blue, _ => SKColors.Yellow });
        }
        using var data = bitmap.Encode(SKEncodedImageFormat.Png, 100);
        return data.ToArray();
    }

    static bool IsBook(string kind) => kind is "fods" or "ods" or "xlsx";

    static bool IsText(string kind) => kind is "fodt" or "odt" or "docx";

    /// <summary>A file saved in the format of Office or in OpenDocument's.</summary>
    protected static byte[] Saved(string kind, byte[] file, bool office)
    {
        if (IsBook(kind))
        {
            using var book = Workbook.Open(file);
            return book.ToArray(office ? WorkbookFormat.OpenXml : WorkbookFormat.OpenDocument);
        }
        if (IsText(kind))
        {
            using var document = WordDocument.Open(file);
            return document.ToArray(office ? WordFormat.OpenXml : WordFormat.OpenDocument);
        }
        using var deck = PresentationDocument.Open(file);
        return deck.ToArray(office ? PresentationFormat.OpenXml : PresentationFormat.OpenDocument);
    }

    /// <summary>
    /// The same colors in what is saved of an OpenDocument file: a copy in the format of Office, and one of that in OpenDocument again, written anew.
    /// Edges may lie a hundredth of a millimeter elsewhere there, so a place beside one may be a little lighter.
    /// </summary>
    /// <param name="inBook">The colors in a copy of a workbook, which prints as Excel prints it, its rows lower and its columns wider than the file says.</param>
    protected void Copied(string what, string kind, byte[] file, string places, string colors, int room = 5, string? inBook = null)
    {
        var (office, own) = IsBook(kind) ? ("xlsx", "ods") : IsText(kind) ? ("docx", "odt") : ("pptx", "odp");
        var copy = Saved(kind, file, true);
        Shows($"{what}, saved as .{office}", office, copy, places, inBook ?? colors, room);
        var (back, name) = (Saved(office, copy, false), $"{what}, saved as .{own}");
        if (!Asked(own, back, name, "colors", places, colors))
            Colored(name, Pages(own, back), places, inBook ?? colors, room);
    }

    /// <summary>Stands for a color that may be any.</summary>
    protected const string Any = "any";

    static SKBitmap Drawn(PageScene page, double dots) => SKBitmap.Decode(SkiaScene.Png(page, dots / 96));

    int number;

    /// <summary>How many files were written for a look.</summary>
    protected int Number => number;

    /// <summary>With FREESLATE_PLACES the files go into a folder, for a look at what LibreOffice prints of them, and true comes back.</summary>
    protected bool Asked(string kind, byte[] file, params string[] told)
    {
        if (Environment.GetEnvironmentVariable("FREESLATE_PLACES") is not { Length: > 0 } folder)
            return false;
        var path = Path.Combine(folder, $"paint{++number:000}.{kind}");
        File.WriteAllBytes(path, file);
        File.AppendAllText(Path.Combine(folder, "paint.txt"), $"{path}\t{string.Join('\t', told)}\n");
        return true;
    }

    /// <summary>The colors in some places of the pages, in millimeters from their corner ("10,20 30,20|10,10"), each part of a color off by a few of 255 at most.</summary>
    protected void Shows(string what, string kind, byte[] file, string places, string colors, int room = 5)
    {
        if (Asked(kind, file, what, "colors", places, colors))
            return;
        Colored(what, Pages(kind, file), places, colors, room);
    }

    protected void Colored(string what, IReadOnlyList<PageScene> pages, string places, string colors, int room = 5)
    {
        const double dots = 144;
        var got = places.Split('|').Select((some, i) =>
        {
            if (i >= pages.Count)
                return "no page";
            using var picture = Drawn(pages[i], dots);
            return string.Join(' ', some.Split(' ').Select(place => place.Split(',').Select(v => (int)(double.Parse(v, CultureInfo.InvariantCulture) / 25.4 * dots)).ToArray() is var at && at[0] < picture.Width && at[1] < picture.Height
                ? picture.GetPixel(at[0], at[1]) is var c && c.Alpha < 128 ? "ffffff" : $"{c.Red:x2}{c.Green:x2}{c.Blue:x2}" : "outside"));
        }).ToList();
        static int Part(string color, int at) => int.Parse(color.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        bool Alike(string a, string b) => a == b || b == Any || a.Length == 6 && b.Length == 6 && new[] { 0, 2, 4 }.All(k => Math.Abs(Part(a, k) - Part(b, k)) <= room);
        var (all, said) = (string.Join('|', got), colors.Split('|', ' '));
        var same = all.Split('|', ' ') is var each && each.Length == said.Length && each.Zip(said).All(p => Alike(p.First, p.Second));
        Is(what, colors, same ? colors : all);
    }

    /// <summary>The middles of the dark lines met on the way from one place to another, in points from its beginning.</summary>
    static List<double> Met(PageScene page, string way)
    {
        const double dots = 1200;
        using var picture = Drawn(page, dots);
        var ends = way.Split(' ', ',').Select(v => double.Parse(v, CultureInfo.InvariantCulture) / 25.4 * dots).ToArray();
        var length = Math.Sqrt(Math.Pow(ends[2] - ends[0], 2) + Math.Pow(ends[3] - ends[1], 2));
        var met = new List<double>();
        double? from = null;
        for (var i = 0; i <= (int)length; i++)
        {
            var c = picture.GetPixel((int)(ends[0] + (ends[2] - ends[0]) * i / length), (int)(ends[1] + (ends[3] - ends[1]) * i / length));
            if (c.Alpha > 0 && c.Red + c.Green + c.Blue < 3 * 225)
                from ??= i;
            else if (from is { } begun)
            {
                met.Add((begun + i) / 2 / dots * 72);
                from = null;
            }
        }
        return met;
    }

    /// <summary>The lines met on the way from one place to another, in millimeters: how many, where the first is and how far they stand apart, in points.</summary>
    protected void Ruled(string what, string kind, byte[] file, string way, string wanted)
    {
        if (Asked(kind, file, what, "lines", way, wanted))
            return;
        var met = Met(Pages(kind, file)[0], way);
        var got = met.Count < 2 ? $"{met.Count}" : string.Create(CultureInfo.InvariantCulture, $"{met.Count} from {met[0]:0.00} by {(met[^1] - met[0]) / (met.Count - 1):0.00}");
        var (a, b) = (Regex.Matches(got, "[0-9.]+"), Regex.Matches(wanted, "[0-9.]+"));
        var same = a.Count == b.Count && a.Zip(b).All(p => Math.Abs(double.Parse(p.First.Value, CultureInfo.InvariantCulture) - double.Parse(p.Second.Value, CultureInfo.InvariantCulture)) < 0.07);
        Is(what, wanted, same ? wanted : got);
    }

    /// <summary>Where the lines met on a way stand, each by itself, in points from its beginning.</summary>
    protected void Crossed(string what, string kind, byte[] file, string way, string wanted)
    {
        if (!Asked(kind, file, what, "crossed", way, wanted))
            Crossed(what, Pages(kind, file), way, wanted);
    }

    protected void Crossed(string what, IReadOnlyList<PageScene> pages, string way, string wanted) =>
        Near(what, wanted, string.Join(' ', Met(pages[0], way).Select(m => m.ToString("0.0", CultureInfo.InvariantCulture))), 0.25);

    /// <summary>Where the words of the first page begin on their lines ("word@x,y;…"), in points.</summary>
    protected void Stands(string what, string kind, byte[] file, string wanted)
    {
        if (Asked(kind, file, what, "words", "", wanted))
            return;
        Near(what, wanted, string.Join(';', OdsPageSteps.Texts(Pages(kind, file)[0].Items).Select(t => string.Create(CultureInfo.InvariantCulture, $"{t.Text}@{t.X:0.0},{t.Y:0.0}"))), 0.25);
    }

    /// <summary>Two texts that are alike but for their numbers, which lie within a room of each other.</summary>
    void Near(string what, string wanted, string got, double room)
    {
        const string number = "[0-9]+\\.[0-9]+";
        var (a, b) = (Regex.Matches(got, number), Regex.Matches(wanted, number));
        var same = Regex.Replace(got, number, "") == Regex.Replace(wanted, number, "")
            && a.Zip(b).All(p => Math.Abs(double.Parse(p.First.Value, CultureInfo.InvariantCulture) - double.Parse(p.Second.Value, CultureInfo.InvariantCulture)) <= room);
        Is(what, wanted, same ? wanted : got);
    }
}
