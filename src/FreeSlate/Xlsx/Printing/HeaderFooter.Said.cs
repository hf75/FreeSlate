using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The headers and footers of a sheet that prints in the sizes its file says (see <see cref="SaidSizes"/>): their lines are as high as
/// their letters, stand in the middle of the room they have, and take more of it where that is too low for them (measured with LibreOffice 26.8).
/// </summary>
static partial class HeaderFooter
{
    /// <summary>The points of the highest of a sheet's headers or footers at 100 percent.</summary>
    /// <param name="shown">Whether there is one, be it empty: that is as high as a line in the letters of plain cells (measured).</param>
    public static double Needed(SheetPrint print, bool footer, bool shown)
    {
        var most = 0.0;
        if (shown && print.Sheet.Workbook is var book && book.Styles.DefaultFont is var plain)
        {
            var (up, down) = SaidSizes.Letters(book.Faces.Font(PrintMetrics.FamilyOf(plain, book.Styles), plain.Family, plain.Bold, plain.Italic).Data);
            most = (up + down) * plain.Size;
        }
        if (print.Settings.HeaderFooter is not { } texts)
            return most;
        foreach (var (index, number) in ((int, int)[])[(0, 1), (1, 2), (2, 3)])
        {
            var (above, below, kind) = texts.Of(index, number);
            if ((footer ? below : above) is { Length: > 0 } code)
                most = Math.Max(most, Parse(code, print, number, null, (footer ? "F" : "H") + kind).Max(part => part.Lines.Sum(line => Reach(line, print) is var (up, down) ? up + down : 0)));
        }
        return most;
    }

    /// <summary>How far the runs of a line reach above their baseline and below it, in points.</summary>
    static (double Above, double Below) Reach(List<Run> line, SheetPrint print)
    {
        var (above, below) = (0.0, 0.0);
        foreach (var run in line)
        {
            var (up, down) = run.Picture is { } picture ? (picture.Height, 0)
                : SaidSizes.Letters(print.Sheet.Workbook.Faces.Font(run.Family, 0, run.Bold, run.Italic).Data) is var (ascent, descent) ? (ascent * run.Size, descent * run.Size) : default;
            (above, below) = (Math.Max(above, up), Math.Max(below, down));
        }
        return (above, below);
    }

    static void Said(SheetPrint print, List<(char Where, List<List<Run>> Lines)> parts, bool footer, SvgPaint paint, List<SceneItem> items)
    {
        var band = print.Band(footer);
        var pixels = (double)Paper.Dpi / 72 * print.Scale / 100;
        var room = (print.BandHeight(footer) - band.Gap) * pixels;
        // One of a height of its own that leaves nothing for words shows none.
        if (band.Fixed && room <= 0)
            return;
        var edge = footer ? print.PageHeight - Paper.InchPixels(print.Settings.Footer) - room : Paper.InchPixels(print.Settings.Header);
        var (from, to) = (print.Left + band.Left * Paper.Dpi / 72, print.PageWidth - print.Right - band.Right * Paper.Dpi / 72);
        foreach (var (where, lines) in parts)
        {
            if (lines.All(line => line.All(run => run.Empty)))
                continue;
            var fromRight = FromRight(lines);
            var heights = lines.ConvertAll(line => Reach(line, print));
            var y = edge + Math.Max(0, (room - heights.Sum(h => h.Above + h.Below) * pixels) / 2);
            for (var i = 0; i < lines.Count; i++)
            {
                var laid = lines[i].SelectMany(run => Split(LaySaid(run, print), print)).ToList();
                var width = laid.Sum(p => p.Advance);
                var x = where switch { 'L' => from, 'R' => to - width, _ => (from + to - width) / 2 };
                y += heights[i].Above * pixels;
                foreach (var piece in Seen(laid, fromRight))
                {
                    if (piece.Run.Picture is { } picture)
                        items.AddRange(print.Pictures.Render(picture, paint, x * Pt, (y - piece.Pixels) * Pt, piece.Drawn * Pt, piece.Pixels * Pt));
                    else if (piece.Run.Text.Length > 0)
                        Paint(piece, x, y + piece.Rise, items);
                    x += piece.Advance;
                }
                y += heights[i].Below * pixels;
            }
        }
    }

    static Piece LaySaid(Run run, SheetPrint print)
    {
        var font = print.Sheet.Workbook.Faces.Font(run.Family, 0, run.Bold, run.Italic);
        if (run.Picture is { } picture)
        {
            var (wide, high) = (print.FontPixels(picture.Width), print.FontPixels(picture.Height));
            return new Piece(run, font, print.Widths(run.Family, 0, 1, false, false), high, wide, 0, 0, high, 0, wide);
        }
        var full = print.FontPixels(run.Size);
        var pixels = run.Shift == FreeSlate.Xlsx.Styles.FontVerticalAlign.Baseline ? full : print.FontPixels(run.Size * 2 / 3);
        var widths = print.Widths(run.Family, 0, pixels, run.Bold, run.Italic);
        var rise = run.Shift switch
        {
            FreeSlate.Xlsx.Styles.FontVerticalAlign.Superscript => -(full / 2),
            FreeSlate.Xlsx.Styles.FontVerticalAlign.Subscript => (int)Math.Round(full / 5.0, MidpointRounding.AwayFromZero),
            _ => 0,
        };
        return new Piece(run, font, widths, pixels, widths.Width(run.Text), 0, rise, 0, 0);
    }
}
