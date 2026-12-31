using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// The letters of a sheet on the screen: each on whole pixels, as Windows draws them, so that a letter looks the same wherever it stands, lying, slanted or of a
/// quarter turn. Drawn larger than the window's pixels they stand between the pixels.
/// </summary>
sealed class LetterSteps : SmallSteps
{
    public override string Name => "letters";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Letters");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { GridLines = false, Headings = false };
        sheet.Select(new RangeRef(200, 60, 200, 60));
        sheet.SetRowHeight(1, 1, 160);
        sheet.SetValue(1, 1, "H     H      H     H");
        foreach (var degrees in new[] { 0, 90, 30, 50, 65 })
        {
            sheet.Format("B2", new FormatChange { TextRotation = degrees });
            foreach (var zoom in new[] { 75, 100, 130, 200 })
                Is($"turned by {degrees} at {zoom} %", (4, 1), Letters(new SheetWindow(sheet, 900, 500) { Zoom = zoom }, 1, degrees > 45));
        }
        sheet.Format("B2", new FormatChange { TextRotation = 0 });
        var window = new SheetWindow(sheet, 900, 500);
        Is("a scene for the screen says how large its pixels are", 0.75, window.Paint().Pixel);
        Is("larger, they stand between the pixels", true, Letters(window, 1.37, false) is (4, > 1));
    }

    /// <summary>How many letters a picture shows, and how many different ones: what white columns part, or white rows.</summary>
    static (int Count, int Different) Letters(SheetWindow window, double scale, bool rows)
    {
        using var picture = SKBitmap.Decode(SkiaScene.Png(window.Paint(), scale));
        bool Ink(int x, int y) => x >= 0 && x < picture.Width && y >= 0 && y < picture.Height && picture.GetPixel(x, y).Red < 255;
        var (along, across) = rows ? (picture.Height, picture.Width) : (picture.Width, picture.Height);
        var found = new List<string>();
        for (var i = 0; i < along; i++)
        {
            var start = i;
            while (i < along && Enumerable.Range(0, across).Any(k => rows ? Ink(k, i) : Ink(i, k)))
                i++;
            if (i == start)
                continue;
            var first = Enumerable.Range(0, across).First(k => Enumerable.Range(start, i - start).Any(j => rows ? Ink(k, j) : Ink(j, k)));
            found.Add(string.Join(' ', from j in Enumerable.Range(start, i - start)
                                       from k in Enumerable.Range(first, Math.Min(40, across - first))
                                       select rows ? picture.GetPixel(k, j).Red : picture.GetPixel(j, k).Red));
        }
        return (found.Count, found.Distinct().Count());
    }
}
