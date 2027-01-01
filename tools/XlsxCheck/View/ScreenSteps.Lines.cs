using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;

namespace XlsxCheck.View;

// Lines of text stretched over their cell, the dashes in slicers and the axis of wins and losses.
sealed partial class ScreenSteps
{
    /// <summary>
    /// The pixels left in a stretched line of three spaces: each space takes its part of what is left for it and those after it, to the nearest pixel, half of one upwards. One that is
    /// left over goes to the second space, two to the first and the second (print/c-valign, whose words stand so in Excel's window).
    /// </summary>
    void StretchedLines()
    {
        using var book = Workbook.Create("Lines");
        var sheet = book.Sheets[0];
        // 126 pixels at 100 percent.
        sheet.SetColumnWidth("A", 121 / 7.0);
        sheet.SetRowHeight(0, 0, 60);
        sheet["A1"] = "A text long enough to wrap over three lines in this cell";
        sheet.Format("A1", new FormatChange { Horizontal = HorizontalAlignment.Distributed, Vertical = VerticalAlignment.Top });
        foreach (var (zoom, expected) in new[]
        {
            (75, "A text long enough 1 2 1|to wrap over three 1 1 1|lines in this cell 6 6 5"),
            (100, "A text long enough 1 2 1|to wrap over three 2 2 2|lines in this cell 8 9 8"),
            (130, "A text long enough 5 5 4|to wrap over three 4 5 4|lines in this cell 14 15 14"),
            (200, "A text long enough 6 7 6|to wrap over three 7 8 7|lines in this cell 21 21 21"),
        })
        {
            var window = new SheetWindow(sheet, 1200, 700) { Zoom = zoom };
            var cell = window.Bounds(new RangeRef(0, 0, 0, 0))!.Value;
            var widths = book.TextMeasurer.Font("Calibri", 11 * zoom / 100.0, false, false);
            var lines = Written(window.Paint()).Where(t => t.X / 0.75 > cell.X && t.Y / 0.75 > cell.Y).GroupBy(t => t.Y).OrderBy(g => g.Key).Select(line =>
            {
                var along = line.OrderBy(t => t.X).ToList();
                // What is between two words beyond the width of a space.
                return $"{string.Join(" ", along.Select(t => t.Text))} {string.Join(" ", along.Zip(along.Skip(1), (a, b) => Math.Round((b.X - a.X) / 0.75) - widths.Width(a.Text + " ")))}";
            });
            Is($"a stretched text at {zoom} %", expected, string.Join("|", lines));
        }
    }

    /// <summary>
    /// The dashes around the items of a slicer are laid from the slicer's own corner: where the gaps of some of its lines lie, by the remainder of their places by four
    /// (print/l-slicers, view/r-slicers: the sheets "Own" in Excel's window).
    /// </summary>
    void SlicerDashes()
    {
        foreach (var (file, expected) in new[]
        {
            (Path.Combine("print", "l-slicers.xlsx"), "75: 53 2, 71 0; 100: 71 2, 95 2; 130: 92 0, 166 2; 200: 141 1, 191 3"),
            (Path.Combine("view", "r-slicers.xlsx"), "75: 53 3, 71 1; 100: 71 2, 95 2; 130: 92 0, 166 2; 200: 141 1, 191 3"),
        })
        {
            using var book = Workbook.Open(Path.Combine(Repo.Corpus, file));
            // The pictures are of a German Excel, whose columns are wider.
            book.Culture = Culture.Get("de-DE");
            var found = new List<string>();
            foreach (var (zoom, rows) in new[] { (75, new[] { 53, 71 }), (100, [71, 95]), (130, [92, 166]), (200, [141, 191]) })
            {
                using var picture = SKBitmap.Decode(ViewCheck.Picture(book.Sheets.First(s => s.Name == "Own"), zoom));
                found.Add($"{zoom}: {string.Join(", ", rows.Select(row => $"{row} {Gap(row)}"))}");

                int Gap(int row)
                {
                    bool Blue(int x) => picture.GetPixel(x, row) is { Red: 0, Green: 0x50, Blue: 0xB0 };
                    var gaps = Enumerable.Range(3, 1190).Where(x => !Blue(x) && Blue(x - 1) && Blue(x - 2) && Blue(x - 3) && Blue(x + 1) && Blue(x + 2) && Blue(x + 3)).ToList();
                    return gaps.Count > 20 && gaps.TrueForAll(x => x % 4 == gaps[0] % 4) ? gaps[0] % 4 : -1;
                }
            }
            Is($"dashes in the slicer of {file.Replace('\\', '/')}", expected, string.Join("; ", found));
        }
    }

    /// <summary>The line below the header of a timeline, whose caption has 11 or 16 points, by the row of the timeline (print/l-timelines, the sheet "Styles" in Excel's window).</summary>
    void TimelineHeaders()
    {
        using var book = Workbook.Open(Path.Combine(Repo.Corpus, "print", "l-timelines.xlsx"));
        book.Culture = Culture.Get("de-DE");
        var sheet = book.Sheets.First(s => s.Name == "Styles");
        foreach (var (name, expected) in new[] { ("T1", "75: 22; 100: 27; 130: 34; 200: 50"), ("Own", "75: 31; 100: 39; 130: 49; 200: 73") })
        {
            var found = new List<string>();
            foreach (var zoom in new[] { 75, 100, 130, 200 })
            {
                var window = new SheetWindow(sheet, 2400, 1700) { Zoom = zoom };
                var place = window.Bounds(sheet.Drawings.First(d => d.Name == name))!.Value;
                using var picture = SKBitmap.Decode(SkiaScene.Png(window.Paint(), 1));
                var (left, top) = ((int)place.X, (int)Math.Round(place.Y, MidpointRounding.AwayFromZero));
                var (around, across) = (picture.GetPixel(left + 20, top + 5), Enumerable.Range(left + 20, (int)place.Width - 40));
                var line = Enumerable.Range(top + 10, 100).First(y => picture.GetPixel(left + 20, y) is var color && color != around && across.All(x => picture.GetPixel(x, y) == color));
                found.Add($"{zoom}: {line - top}");
            }
            Is($"the header's line of the timeline {name}", expected, string.Join("; ", found));
        }
    }

    /// <summary>The axis of wins and losses in rows of 40, 53, 69 and 106 pixels (view/n-sparks) and of 15, 20, 26 and 40 (print/d-sparks).</summary>
    void AxisOfWins()
    {
        using var book = Workbook.Create("Wins");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Headings = false };
        sheet.Select(new RangeRef(200, 60, 200, 60));
        sheet.SetColumnWidth("A", 24);
        sheet.SetRowHeight(0, 0, 40);
        sheet.SetRowHeight(1, 1, 15);
        for (var k = 0; k < 4; k++)
            sheet.SetValue(0, 12 + k, k % 2 == 0 ? 1 : -1);
        foreach (var cell in new[] { "A1", "A2" })
            sheet.AddSparklines(cell, "M1:P1", new SparklineLook { Type = SparklineType.WinLoss, Color = StyleColor.FromRgb(0x376092), Axis = true });
        foreach (var (zoom, expected) in new[] { (75, "20-20 7-7"), (100, "26-26 10-10"), (130, "33-34 12-13"), (200, "51-53 19-21") })
        {
            var window = new SheetWindow(sheet, 600, 300) { Zoom = zoom };
            using var picture = SKBitmap.Decode(SkiaScene.Png(window.Paint(), 1));
            Is($"the axis of wins and losses at {zoom} %", expected, string.Join(" ", new[] { 0, 1 }.Select(row =>
            {
                var place = window.Bounds(new RangeRef(row, 0, row, 0))!.Value;
                var rows = Enumerable.Range(0, (int)place.Height).Where(y => picture.GetPixel(40, (int)place.Y + y) is { Red: 0, Green: 0, Blue: 0 }).ToList();
                return rows.Count > 0 ? $"{rows[0]}-{rows[^1]}" : "none";
            })));
        }
    }

    /// <summary>The texts of a scene in the order they are drawn.</summary>
    static List<TextItem> Written(PageScene scene)
    {
        var all = new List<TextItem>();
        Go(scene.Items);
        return all;

        void Go(List<SceneItem> items)
        {
            foreach (var item in items)
            {
                if (item is TextItem text)
                    all.Add(text);
                else if (item is IHoldsItems holder)
                    Go(holder.Items);
            }
        }
    }
}
