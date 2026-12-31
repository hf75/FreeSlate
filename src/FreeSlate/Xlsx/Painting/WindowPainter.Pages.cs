using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Rendering;
using FreeSlate.Text;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The page layout, measured at 50, 100 and 200 percent (n-layout): pages on a gray ground, those no cell lies on gray too,
/// with their headers and footers as they print, or gray words where there are none; headings only beside the cells of each
/// page; and rulers over and beside the page with the active cell, green along it.
/// </summary>
sealed partial class WindowPainter
{
    /// <summary>The size of the gray words in pixels at 100 percent; those on pages without cells keep it at every zoom.</summary>
    const double HintSize = 64 / 3.0;

    /// <summary>The pages under the cells: their ground, their headers and footers, the gray words and the lines before their first cells.</summary>
    void PageGrounds(PageLayout pages, SvgPaint paint, PageScene scene)
    {
        var (print, sheet) = (pages.Print, device.Sheet);
        var words = sheet.Workbook.Culture.Language.PageHints;
        var zoom = device.Percent / 100;
        PrintJob? job = null;
        foreach (var down in pages.Down)
        foreach (var across in pages.Across)
        {
            var used = down.Used && across.Used;
            Rect(across.Start - 1, down.Start - 1, across.Size + 2, down.Size + 2, pages.White || !used ? colors.PageEdge : colors.GridLines);
            Rect(across.Start, down.Start, across.Size, down.Size, used ? colors.Ground : colors.EmptyPage);
            Func<int, int> width = device.ColumnWidth, height = device.RowHeight;
            var (left, top) = (across.Start + PageLayout.Inside(device, pages.Unit, pages.White, across.Lines, false), down.Start + PageLayout.Inside(device, pages.Unit, pages.White, down.Lines, true));
            if (at.View.GridLines)
            {
                var (wide, high) = (PageLayout.Lines(print, across.Lines, false).Sum(width), PageLayout.Lines(print, down.Lines, true).Sum(height));
                Rect(left - 1, top - 1, wide + 1, 1, colors.GridLines);
                Rect(left - 1, top - 1, 1, high + 1, colors.GridLines);
            }
            if (!used)
                Clip(across.Start, down.Start, across.Size, down.Size, [Hint(words.Data, Math.Floor(left + 2 + 10.5 * zoom), null, Math.Ceiling(top + 24 + 10 * zoom), HintSize)]);
            if (!pages.White)
                continue;
            var number = pages.Number(across, down);
            var counted = (print.Settings.FirstPageNumber ?? 1) - 1 + number;
            var (header, footer, _) = print.Settings.HeaderFooter?.Of(number, counted) ?? default;
            // In the middle between the paper's margin and that of the header or footer.
            var middle = across.Start + across.Size / 2.0;
            if (string.IsNullOrEmpty(header))
                items.Add(Hint(words.Header, null, middle, down.Start + (Paper.InchPixels(print.Settings.Header) + print.Top) / 2.0 * pages.Unit, HintSize * zoom, true));
            if (string.IsNullOrEmpty(footer))
                items.Add(Hint(words.Footer, null, middle, down.End - (Paper.InchPixels(print.Settings.Footer) + print.Bottom) / 2.0 * pages.Unit, HintSize * zoom, true));
            if (!used || string.IsNullOrEmpty(header) && string.IsNullOrEmpty(footer))
                continue;
            job ??= sheet.Workbook.PrintNow(pages.Used.Across * pages.Used.Down);
            var drawn = new List<SceneItem>();
            HeaderFooter.Draw(new PrintPage(print, 0, down.Lines, across.Lines) { Index = number, Number = counted }, job, paint, drawn);
            scene.Keeps = SheetPainter.Kept(scene.Keeps, print.Pictures.Kept);
            var (css, scale) = (pt * 96 / 72, pages.Unit * pt / Paper.Point);
            items.Add(new TransformItem(Matrix.Translate(flow.X(across.Start, across.Size) * css, down.Start * css).Then(Matrix.Scale(scale, scale)), drawn));
        }
    }

    /// <summary>One of the gray words, from a place on or about a middle, on a baseline or, as those of headers, about a height.</summary>
    TextItem Hint(string text, double? from, double? middle, double place, double size, bool about = false)
    {
        var pixels = Math.Max(1, (int)Math.Round(size));
        var font = device.Sheet.Workbook.Faces.Font("Segoe UI", 2, false, false);
        var widths = device.Widths("Segoe UI", 2, pixels, false, false);
        var wide = widths.Width(text);
        var (ascent, descent, _) = device.Vertical(font.Data, pixels);
        var x = from ?? Math.Round(middle!.Value - wide / 2.0);
        return SheetPainter.Text(text, flow.X(x, wide), about ? Math.Floor(place - (ascent + descent) / 2.0) + ascent : Math.Round(place), widths, font, pixels, pt, Rgb(colors.Hint), false, false);
    }

    /// <summary>
    /// The rulers of the page with the active cell, in centimeters or, in the United States, in inches: a line, under it a mark
    /// for each quarter, half and whole step, counted from the margin (without white space from the first cell, and without the
    /// line), and the numbers of the whole ones; at small zooms every second, fifth or tenth is named. The inches, and the steps
    /// from five on, are not measured.
    /// </summary>
    void Rulers(PageLayout pages)
    {
        // How far the paper goes in a step, in the window's pixels.
        var inches = device.Sheet.Workbook.Culture.RegionName.EndsWith("-US", StringComparison.Ordinal);
        var whole = pages.Unit * 600 / (inches ? 1 : 2.54);
        var step = ((int[])[1, 2, 5, 10, 20, 50]).FirstOrDefault(s => s * whole >= 30, 100);
        // The digits keep their size at every zoom, and their font, where texts in cells of that size have small letters.
        const int pixels = 9;
        var font = device.Sheet.Workbook.Faces.Font("Segoe UI", 2, false, false);
        var widths = device.Widths("Segoe UI", 2, pixels, false, false, full: 100);
        foreach (var rows in new[] { false, true })
        {
            var strip = (rows ? pages.Down : pages.Across).FirstOrDefault(s => (rows ? active.Row : active.Column) is var line && line >= s.Lines.First && line <= s.Lines.Last);
            if (strip.Size == 0)
                continue;
            var (deep, print) = (rows ? 19 : 17, pages.Print);
            var (ahead, behind) = rows ? (print.Top, print.Bottom) : print.FromRight ? (print.Right, print.Left) : (print.Left, print.Right);
            var before = !pages.White ? PageLayout.Inside(device, pages.Unit, false, strip.Lines, rows) : (int)Math.Round(ahead * pages.Unit);
            var after = pages.White ? (int)Math.Round(behind * pages.Unit) : 0;
            var zero = strip.Start + before;
            // Behind the margin the steps are those of the paper: rows print a little lower than they show. Columns are as wide as they print, but for the part of a pixel the
            // steps leave out.
            var follows = rows && PageLayout.Inside(device, pages.Unit, pages.White, strip.Lines, rows) == before;
            double Place(double paper)
            {
                double place = zero;
                foreach (var line in follows && paper > 0 ? PageLayout.Lines(print, strip.Lines, rows) : [])
                {
                    var (own, shown) = (print.RowHeight(line), device.RowHeight(line));
                    if (paper <= own)
                        return Math.Round(place + (own > 0 ? paper * shown / own : 0));
                    (place, paper) = (place + shown, paper - own);
                }
                return Math.Round(place + paper * pages.Unit);
            }
            void Bar(double along, double from, double long_, double thick, RgbColor color)
            {
                if (rows)
                    Rect(from, along, thick, long_, color);
                else
                    Rect(along, from, long_, thick, color);
            }
            var drawn = Drawn(() =>
            {
                Bar(strip.Start, 11, strip.Size, deep, Rgb(colors.Desk));
                Bar(strip.Start, 11, before, deep, Rgb(colors.EmptyPage));
                Bar(strip.End - after, 11, after, deep, Rgb(colors.EmptyPage));
                if ((rows ? at.Rows : at.Columns).FirstOrDefault(t => t.Span(rows ? active.Row : active.Column, rows ? active.LastRow : active.LastColumn) != null) is { } track && selection.Count > 0
                    && track.Span(rows ? active.Row : active.Column, rows ? active.LastRow : active.LastColumn) is var (from, to))
                {
                    (from, to) = (Math.Max(from, track.At[0]), Math.Min(to, track.At[^1]));
                    for (var k = 0; k < deep; k++)
                        Bar(from, 11 + k, to - from, 1, Between(Rgb(colors.WholeHeading), Rgb(colors.Ground), k / (double)deep));
                    // The green line the headings have beside the cells stands here where they do not show.
                    if (!at.View.Headings)
                        Bar(from, 11 + deep - 3, to - from, 2, Rgb(colors.Selection));
                }
                if (pages.White)
                    Bar(strip.Start, 10, strip.Size, 1, Rgb(colors.RulerLine));
                var quarter = step * whole / pages.Unit / 4;
                for (var k = -(int)(before / pages.Unit / quarter); k * quarter * pages.Unit < 2 * strip.Size; k++)
                {
                    var place = Place(k * quarter);
                    if (k == 0 || place < strip.Start)
                        continue;
                    if (place >= strip.End)
                        break;
                    Bar(place, 11, 1, k % 4 == 0 ? k < 0 || !at.View.Headings ? deep - 3 : deep : k % 2 == 0 || step > 1 ? 7 : 1, Rgb(colors.RulerLine));
                    if (k % 4 != 0)
                        continue;
                    var text = (Math.Abs(k / 4) * step).ToString(CultureInfo.InvariantCulture);
                    var wide = widths.Width(text);
                    if (!rows)
                        items.Add(SheetPainter.Text(text, flow.X(place, 1) - wide - 1, 20, widths, font, pixels, pt, Rgb(colors.HeadingText), false, false));
                    else
                    {
                        var css = pt * 96 / 72;
                        items.Add(new TransformItem(Matrix.Translate(flow.X(flow.FromRight ? 16 : 19) * css, (place + 2 + wide) * css).Then(Matrix.Rotate(-90)), [SheetPainter.Text(text, 0, 0, widths, font, pixels, pt, Rgb(colors.HeadingText), false, false)]));
                    }
                }
            });
            if (rows)
                Clip(10, pages.Top, 20, at.Height - pages.Top, drawn);
            else
                Clip(pages.Left, 10, at.Width - pages.Left, 18, drawn);
        }
    }
}
