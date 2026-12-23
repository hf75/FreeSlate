using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The pages of a window in the page layout, measured at 50 to 200 percent (n-layout): the whole sheet cut into pages as it
/// prints without a print area, also behind its last cell, side by side and one below the other. Cells are as large as the
/// zoom says and the paper around them by as much larger as the sheet prints smaller; columns are as wide as they print, each
/// in whole pixels. Each page has a frame of a pixel, and eight pixels part it from the next. Without its white space a page
/// is only its cells with four pixels before and three behind them, and a single pixel between it and the next one.
/// </summary>
sealed class PageLayout
{
    /// <summary>The room of the rulers, and of what parts the headings, or the rulers alone, from the pages.</summary>
    public const int RulerWide = 28, RulerHigh = 25, Aside = 11;

    /// <summary>The pixels of a page without white space before its cells, and those behind them too.</summary>
    const int BareBefore = 4, BareAround = 7;

    /// <summary>A column of pages or a row of them: the sheet's columns or rows on them, where they begin in the window and how large they are, and whether anything of the sheet lies on them.</summary>
    public readonly record struct Strip(int Index, Span Lines, int Start, int Size, bool Used)
    {
        public int End => Start + Size;
    }

    public required SheetPrint Print { get; init; }

    /// <summary>The window's pixels a pixel of the printer is.</summary>
    public required double Unit { get; init; }

    /// <summary>Whether the pages show with their margins, headers and footers.</summary>
    public required bool White { get; init; }

    /// <summary>The place in the window the pages begin at, right of and below rulers and headings.</summary>
    public required int Left { get; init; }
    public required int Top { get; init; }

    /// <summary>The pages the window shows, by columns and by rows.</summary>
    public required List<Strip> Across { get; init; }
    public required List<Strip> Down { get; init; }

    /// <summary>How many columns and rows of pages the sheet's cells take.</summary>
    public required (int Across, int Down) Used { get; init; }

    /// <summary>The pixels before the first page, its frame among them, and those from a page's end to the next one's begin.</summary>
    public static int Before(bool white) => white ? 10 : 6;
    public static int Between(bool white) => white ? 10 : 3;

    /// <summary>A page's number, from 1: down and then over, or as the sheet says.</summary>
    public int Number(Strip across, Strip down) => 1 + (Print.Settings.OverThenDown ? down.Index * Used.Across + across.Index : across.Index * Used.Down + down.Index);

    /// <summary>How large a page is.</summary>
    public static int Size(SheetPrint print, double unit, bool white, Span lines, bool rows, Func<int, int> size) =>
        white ? (int)Math.Round((rows ? print.PageHeight : print.PageWidth) * unit) : Lines(print, lines, rows).Sum(size) + BareAround;

    /// <summary>How far into a page its cells begin: behind the margin and, where headings print, their room; centered where the sheet prints so.</summary>
    public static int Inside(SheetPrint print, double unit, bool white, Span lines, bool rows, Func<int, int> size)
    {
        if (!white)
            return BareBefore;
        var (before, after, whole, headings, centered) = rows
            ? (print.Top, print.Bottom, print.PageHeight, print.HeadingHeight, print.Settings.CenterVertically)
            : (print.FromRight ? print.Right : print.Left, print.FromRight ? print.Left : print.Right, print.PageWidth, print.HeadingWidth, print.Settings.CenterHorizontally);
        var inside = (int)Math.Round((before + headings) * unit);
        if (!centered)
            return inside;
        var taken = Lines(print, lines, rows).Sum(size);
        return inside + Math.Max(0, (int)Math.Floor(((whole - before - after - headings) * unit - taken) / 2));
    }

    /// <summary>The rows or columns on a page, the titles it repeats before the others.</summary>
    public static IEnumerable<int> Lines(SheetPrint print, Span span, bool rows)
    {
        if (span.Titles && (rows ? print.Settings.TitleRows : print.Settings.TitleColumns) is { } titles)
        {
            for (var line = titles.First; line <= titles.Last; line++)
                yield return line;
        }
        for (var line = span.First; line <= span.Last; line++)
            yield return line;
    }
}
