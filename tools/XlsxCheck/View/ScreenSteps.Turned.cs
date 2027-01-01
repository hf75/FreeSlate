using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;

namespace XlsxCheck.View;

partial class ScreenSteps
{
    /// <summary>
    /// The pixel the first letter of a turned text stands on, from the corner of its cell. Excel's own pictures of the same cells (Windows' pictures of the texts
    /// laid over them) have it there: upright and slanted texts, the smallest in Arial in place of the bitmap font.
    /// </summary>
    void TurnedTexts()
    {
        using var book = Workbook.Create("Turned");
        var sheet = book.Sheets[0];
        sheet.View = sheet.View with { Headings = false };
        sheet.Select(new RangeRef(200, 60, 200, 60));
        (string Font, double Size)[] fonts = [("Calibri", 7), ("Calibri", 11), ("Arial", 14), ("Times New Roman", 12), ("Verdana", 10)];
        int[] angles = [90, -90, 45, -45, 20];
        for (var row = 0; row < angles.Length; row++)
        {
            sheet.SetRowHeight(row, row, 45);
            for (var column = 0; column < fonts.Length; column++)
            {
                sheet.SetValue(row, column, "Hg");
                sheet.Format(new RangeRef(row, column, row, column), new FormatChange
                {
                    FontName = fonts[column].Font, FontSize = fonts[column].Size, TextRotation = angles[row], Horizontal = HorizontalAlignment.Left, Vertical = VerticalAlignment.Top,
                });
            }
        }
        foreach (var (zoom, expected) in new[]
        {
            (75, "7,10 13,14 15,19 13,16 12,15 3,1 4,2 5,2 6,2 4,2 6,15 11,20 13,26 11,20 10,19 2,8 3,11 2,14 4,10 2,10 4,13 6,18 7,23 6,19 6,17"),
            (100, "11,14 17,18 21,27 17,20 16,19 4,2 5,2 7,3 6,2 4,2 9,17 13,24 18,35 14,28 12,24 3,9 3,13 4,18 4,15 3,12 5,15 8,23 10,31 8,25 7,21"),
            (130, "14,16 22,24 27,35 22,28 21,27 4,2 8,3 8,4 7,3 6,3 11,21 17,32 22,46 18,38 16,33 3,11 6,18 5,24 4,20 5,16 6,20 10,29 13,40 11,34 10,28"),
            (200, "21,24 34,36 42,54 34,42 32,42 7,3 12,4 14,6 11,4 11,5 16,32 27,50 35,69 28,58 25,51 5,17 8,27 9,35 7,31 9,25 10,28 15,44 19,61 16,50 15,42"),
        })
        {
            var window = new SheetWindow(sheet, 1200, 700) { Zoom = zoom };
            var letters = Firsts(window.Paint());
            var found = new List<string>();
            for (var row = 0; row < angles.Length; row++)
            {
                for (var column = 0; column < fonts.Length; column++)
                {
                    var place = window.Bounds(new RangeRef(row, column, row, column))!.Value;
                    var (x, y) = letters[found.Count];
                    found.Add($"{x - (int)place.X},{y - (int)place.Y}");
                }
            }
            Is($"turned texts at {zoom} %", expected, string.Join(" ", found));
        }
    }

    /// <summary>
    /// The letters above the columns: as far below the top as their size in pixels, or their ascent where that is more; never bold or italic. In a workbook with the font
    /// of Excel's new ones since 2023 they are written in Segoe UI of 10 points.
    /// </summary>
    void Headings()
    {
        foreach (var (font, size, themed, bold, expected) in new[]
        {
            ("Aptos Narrow", 11, true, false, "Segoe UI 10 at 10|Segoe UI 13 at 14|Segoe UI 17 at 18|Segoe UI 27 at 30"),
            ("Aptos Narrow", 11, false, false, "Aptos Narrow 11 at 11|Aptos Narrow 15 at 15|Aptos Narrow 19 at 19|Aptos Narrow 29 at 29"),
            ("Aptos Narrow", 11, true, true, "Aptos Narrow 11 at 11|Aptos Narrow 15 at 15|Aptos Narrow 19 at 19|Aptos Narrow 29 at 29"),
            ("Aptos Narrow", 12, true, false, "Aptos Narrow 12 at 12|Aptos Narrow 16 at 16|Aptos Narrow 21 at 21|Aptos Narrow 32 at 32"),
            ("Segoe UI", 10, false, false, "Segoe UI 10 at 10|Segoe UI 13 at 14|Segoe UI 17 at 18|Segoe UI 27 at 30"),
            ("Times New Roman", 12, false, false, "Times New Roman 12 at 12|Times New Roman 16 at 16|Times New Roman 21 at 21|Times New Roman 32 at 32"),
            ("Trebuchet MS", 10, false, false, "Trebuchet MS 10 at 10|Trebuchet MS 13 at 14|Trebuchet MS 17 at 17|Trebuchet MS 27 at 28"),
        })
        {
            using var book = Workbook.Create("Headings");
            if (themed)
                book.Theme = book.Theme with { BodyFont = font };
            book.ChangeNamedStyle("Normal", new FormatChange { FontName = themed ? null : font, FontScheme = themed ? FontScheme.Minor : null, FontSize = size, Bold = bold });
            var found = new List<string>();
            foreach (var zoom in new[] { 75, 100, 130, 200 })
            {
                var letter = Lying(new SheetWindow(book.Sheets[0], 1200, 700) { Zoom = zoom }.Paint()).Find(t => t.Text == "B")!;
                found.Add($"{letter.Font.Family}{(letter.Bold ? " bold" : "")} {letter.Size / 0.75:0.##} at {letter.Y / 0.75:0.##}");
            }
            Is($"letters above the columns, {font} {size}{(themed ? " by the theme" : "")}{(bold ? ", bold" : "")}", expected, string.Join("|", found));
        }

        static List<TextItem> Lying(PageScene scene)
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

    /// <summary>The pixels the first letters of the turned texts of a scene stand on, in the order they are drawn.</summary>
    static List<(int X, int Y)> Firsts(PageScene scene)
    {
        var found = new List<(int, int)>();
        Go(scene.Items, SKMatrix.Identity, false);
        return found;

        void Go(List<SceneItem> items, SKMatrix to, bool turned)
        {
            foreach (var item in items)
            {
                switch (item)
                {
                    case TransformItem transform:
                        var m = transform.Transform;
                        Go(transform.Items, to.PreConcat(new SKMatrix((float)m.A, (float)m.C, (float)m.E, (float)m.B, (float)m.D, (float)m.F, 0, 0, 1)), turned || m.B != 0);
                        break;
                    case TextItem text when turned:
                        var at = to.MapPoint((float)((text.X + text.Positions[0]) * 96 / 72), (float)(text.Y * 96 / 72));
                        found.Add(((int)Math.Floor(at.X + 0.5), (int)Math.Floor(at.Y + 0.5)));
                        break;
                    case IHoldsItems holder:
                        Go(holder.Items, to, turned);
                        break;
                }
            }
        }
    }
}
