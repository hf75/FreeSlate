using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;
using XlsxCheck.Checks;

namespace XlsxCheck.View;

/// <summary>
/// Where things lie on the screen to the pixel, as measured in Excel's windows (tests/corpus/xlsx/view): the columns, lines and markers of sparklines, what a sheet from
/// right to left turns round, turned texts, the letters of charts and the colors of gradients.
/// </summary>
sealed partial class ScreenSteps : SmallSteps
{
    public override string Name => "screen";

    public override void Run(string folder)
    {
        Sparklines();
        TurnedNotes();
        TurnedTimeline();
        TurnedTexts();
        Headings();
        StretchedLines();
        SlicerDashes();
        TimelineHeaders();
        AxisOfWins();
        ChartLetters();
        Gradients();
    }

    void Sparklines()
    {
        using var book = Workbook.Create("Sparks");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Headings = false };
        sheet.Select(new RangeRef(200, 60, 200, 60));
        sheet.SetColumnWidth("A:C", 24);
        sheet.SetRowHeight(0, 1, 40);
        double[] mixed = [3, 5, -2, 6, 1, 4], above = [3, 5, 2, 6, 1, 4];
        for (var k = 0; k < 6; k++)
        {
            sheet.SetValue(0, 12 + k, mixed[k]);
            sheet.SetValue(1, 12 + k, above[k]);
        }
        var look = new SparklineLook { Color = StyleColor.FromRgb(0x376092), Markers = true, Axis = true };
        sheet.AddSparklines("A1:A2", "M1:R2", look with { Type = SparklineType.Column, Axis = false });
        sheet.AddSparklines("B1", "M1:R1", look with { Type = SparklineType.WinLoss, Axis = false });
        sheet.AddSparklines("C1", "M1:R1", look);
        // The heights of rows of 40, 53, 69 and 106 pixels: the bottom lies as far below the middle as the top above it.
        foreach (var (zoom, columns, over, wins) in new[]
        {
            (75, "16-28 7-28 28-37 3-28 24-28 12-28", "23-37 10-37 30-37 3-37 36-37 16-37", "3-20 20-37"),
            (100, "21-37 10-37 37-48 4-37 31-37 15-37", "30-48 13-48 39-48 4-48 47-48 21-48", "4-26 26-48"),
            (130, "27-48 12-48 48-63 5-48 41-48 20-48", "39-63 16-63 51-63 5-63 62-63 28-63", "5-34 34-63"),
            (200, "42-75 19-75 75-98 8-75 64-75 31-75", "", "8-53 53-98"),
        })
        {
            var window = new SheetWindow(sheet, 1200, 400) { Zoom = zoom };
            using var picture = SKBitmap.Decode(SkiaScene.Png(window.Paint(), 1));
            Is($"columns at {zoom} %", columns, Columns("A1"));
            if (over.Length > 0)
                Is($"columns above zero at {zoom} %", over, Columns("A2"));
            Is($"wins and losses at {zoom} %", wins, string.Join(" ", Columns("B1").Split(' ').Distinct().Order(StringComparer.Ordinal).OrderBy(s => int.Parse(s.Split('-')[0]))));

            string Columns(string cell)
            {
                var place = window.Bounds(RangeRef.Parse(cell))!.Value;
                var (left, top) = ((int)place.X, (int)place.Y);
                bool Blue(int x, int y) => picture.GetPixel(left + x, top + y) is { Red: 0x37, Green: 0x60, Blue: 0x92 };
                var found = new List<string>();
                for (var x = 0; x < place.Width; x++)
                {
                    var rows = Enumerable.Range(0, (int)place.Height).Where(y => Blue(x, y)).ToList();
                    if (rows.Count == 0)
                        continue;
                    found.Add($"{rows[0]}-{rows[^1] + 1}");
                    while (x + 1 < place.Width && Enumerable.Range(0, (int)place.Height).Any(y => Blue(x + 1, y)))
                        x++;
                }
                return string.Join(" ", found);
            }
        }
    }

    /// <summary>Notes on a sheet from right to left lie a pixel right of where a mirror shows those on one from left to right.</summary>
    void TurnedNotes()
    {
        using var book = Workbook.Create("Notes");
        var sheet = book.Sheets[0];
        foreach (var (row, column) in new[] { (1, 1), (8, 3), (15, 6) })
        {
            sheet.SetNote(row, column, "A note of some words");
            sheet.ShowNote(row, column, true);
        }
        foreach (var zoom in new[] { 75, 100, 130, 200 })
        {
            string Places(bool turned)
            {
                sheet.View = sheet.View with { RightToLeft = turned };
                var window = new SheetWindow(sheet, 1601, 900) { Zoom = zoom };
                return string.Join(" ", new CellRef[] { new(1, 1), new(8, 3), new(15, 6) }.Select(cell => window.NoteBounds(cell) is not { } place ? "none"
                    : $"{(turned ? 1602 - place.Right : place.X)},{place.Y}+{place.Width}x{place.Height}"));
            }
            Is($"notes at {zoom} %", Places(false), Places(true));
        }
    }

    /// <summary>What a click on a timeline finds is turned round with the sheet.</summary>
    void TurnedTimeline()
    {
        using var book = Workbook.Create("Data", "Pivot", "Out");
        var sheet = book.Sheets[0];
        (sheet[0, 0], sheet[0, 1]) = ("Date", "Qty");
        for (var k = 0; k < 24; k++)
            (sheet[1 + k, 0], sheet[1 + k, 1]) = (new DateTime(2024, 1, 5).AddMonths(k).ToOADate(), k);
        sheet.Format("A2:A25", new FormatChange { NumberFormat = "yyyy-mm-dd" });
        sheet.AddTable("A1:B25", "Sales");
        var pivot = book.Sheets[1].AddPivotTable("A5", "Sales");
        pivot.AddDataField("Qty");
        var report = book.Sheets[2];
        report.AddTimeline(pivot, "Date", 10, 10, 262, 108);
        string Found(bool turned)
        {
            report.View = report.View with { RightToLeft = turned };
            var window = new SheetWindow(report, 1400, 800);
            var parts = new List<string>();
            for (var y = 35; y < 180; y += 5)
            {
                for (var x = 56; x < 390; x += 10)
                    parts.Add(window.HitTest(turned ? 1399 - x : x, y) is var hit ? $"{hit.Part} {hit.Day:yyyy-MM-dd}" : "");
            }
            return string.Join("\n", parts);
        }
        var (there, turned) = (Found(false).Split('\n'), Found(true).Split('\n'));
        Is("parts of the timeline are found", true, there.Distinct().Count() > 8);
        Is("and turned round", "", string.Join("; ", there.Zip(turned).Select((p, k) => (p, k)).Where(q => q.p.First != q.p.Second).Select(q => $"{56 + q.k % 34 * 10},{35 + q.k / 34 * 5}: {q.p.First} / {q.p.Second}")));
    }
}
