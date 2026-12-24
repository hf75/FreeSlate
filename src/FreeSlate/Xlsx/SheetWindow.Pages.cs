using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

/// <summary>The window in the page layout (<see cref="SheetViewMode.PageLayout"/>), scrolled by pixels over the pages, and the lines of the preview of the page breaks.</summary>
public sealed partial class SheetWindow
{
    /// <summary>How many pixels of the pages are scrolled out at the left and at the top.</summary>
    long pagesX, pagesY;

    /// <summary>The cell to scroll to as soon as the window is laid out in pages.</summary>
    CellRef? toCell;

    WindowLayout LayPages(SheetView view, ScreenDevice device)
    {
        var print = device.Paper!;
        var (unit, white) = (96 / 600.0 * device.Percent / print.Scale, view.WhiteSpace);
        var (usedRow, usedColumn) = print.LastUsed;
        if (toCell is { } cell)
            (pagesX, pagesY, toCell) = (Corner(cell.Column, false), Corner(cell.Row, true), null);
        var (rulerWide, rulerHigh) = view.Ruler ? (PageLayout.RulerWide, PageLayout.RulerHigh) : (0, 0);
        var headingHeight = view.Headings ? device.HeadingHeight : 0;
        var top = rulerHigh + (view.Headings ? headingHeight + 2 * PageLayout.Aside : PageLayout.Aside + 2);
        var (down, usedDown) = Strips(true, top, height, pagesY, Math.Max(0, usedRow));
        var headingWidth = view.Headings ? device.HeadingWidth(down.Count > 0 ? down[^1].Lines.Last : 0) : 0;
        var left = rulerWide + (view.Headings ? headingWidth + 2 * PageLayout.Aside : PageLayout.Aside + 1);
        var (across, usedAcross) = Strips(false, left, width, pagesX, Math.Max(0, usedColumn));
        var (rows, columns) = (Lay(down, true, top, height), Lay(across, false, left, width));
        (firstRow, firstColumn) = (rows[0].Lines is [var row, ..] ? row : 0, columns[0].Lines is [var column, ..] ? column : 0);
        return new WindowLayout
        {
            Device = device, View = view, Width = width, Height = height, Left = view.Headings ? rulerWide + PageLayout.Aside : rulerWide, Top = view.Headings ? rulerHigh + PageLayout.Aside : rulerHigh,
            HeadingWidth = headingWidth, HeadingHeight = headingHeight, Rows = rows, Columns = columns, Split = false,
            Pages = new PageLayout { Print = print, Unit = unit, White = white, Left = left, Top = top, Across = across, Down = down, Used = (usedAcross, usedDown) },
        };

        Func<int, int> Sizes(bool ofRows) => ofRows ? device.RowHeight : device.ColumnWidth;

        // The pages that reach into the window, and how many the sheet's cells take.
        (List<PageLayout.Strip> Shown, int Used) Strips(bool ofRows, int start, int end, long scrolled, int lastUsed)
        {
            var (shown, used, place) = (new List<PageLayout.Strip>(), 1, start + PageLayout.Before(white) - scrolled);
            for (var index = 0; device.Strip(ofRows, index) is { } span; index++)
            {
                var size = PageLayout.Size(print, unit, white, span, ofRows, Sizes(ofRows));
                var holds = span.First <= lastUsed;
                if (holds)
                    used = index + 1;
                if (place + size >= start && place - 1 < end)
                    shown.Add(new PageLayout.Strip(index, span, (int)place, size, holds));
                place += size + PageLayout.Between(white);
                if (place > end && !holds)
                    break;
            }
            return (shown, used);
        }

        Track[] Lay(List<PageLayout.Strip> strips, bool ofRows, int start, int end)
        {
            var tracks = new List<Track>();
            foreach (var strip in strips)
            {
                var lines = PageLayout.Lines(print, strip.Lines, ofRows).ToArray();
                var at = new int[lines.Length + 1];
                at[0] = strip.Start + PageLayout.Inside(print, unit, white, strip.Lines, ofRows, Sizes(ofRows));
                for (var i = 0; i < lines.Length; i++)
                    at[i + 1] = at[i] + Sizes(ofRows)(lines[i]);
                if (at[^1] > start && at[0] < end)
                    tracks.Add(new Track(Math.Clamp(at[0], start, end), Math.Clamp(at[^1], start, end), lines, at));
            }
            return tracks.Count > 0 ? [.. tracks] : [new Track(end, end, [], [end])];
        }

        // Where a row or column begins among the pages; for the first of a page where the page's surroundings begin.
        long Corner(int line, bool ofRows)
        {
            long place = 0;
            for (var index = 0; device.Strip(ofRows, index) is { } span; index++)
            {
                if (line <= span.First)
                    return place;
                if (line <= span.Last)
                    return place + PageLayout.Before(white) + PageLayout.Inside(print, unit, white, span, ofRows, Sizes(ofRows)) + PageLayout.Lines(print, span, ofRows).TakeWhile(l => l < line).Sum(l => (long)Sizes(ofRows)(l));
                place += PageLayout.Size(print, unit, white, span, ofRows, Sizes(ofRows)) + PageLayout.Between(white);
            }
            return place;
        }
    }

    /// <summary>Scrolls the pages to a range that does not show as a whole.</summary>
    void ScrollPagesTo(WindowLayout at, PageLayout pages, RangeRef range)
    {
        if (Place(at, range) is { } place && place.X >= pages.Left && place.Y >= pages.Top && place.Right <= width && place.Bottom <= height)
            return;
        (toCell, layout) = (range.First, null);
    }

    /// <summary>What of a page lies beside its cells: its header or its footer, by its left, middle or right third.</summary>
    static WindowHit PageAt(WindowLayout at, PageLayout pages, double x, double y)
    {
        if (!pages.White || x < pages.Left || y < pages.Top)
            return default;
        foreach (var down in pages.Down)
        foreach (var across in pages.Across)
        {
            if (x < across.Start || x >= across.End || y < down.Start || y >= down.End)
                continue;
            var cell = new CellRef(down.Lines.First, across.Lines.First);
            var (header, footer) = (y - down.Start < pages.Print.Top * pages.Unit, y - down.Start >= down.Size - pages.Print.Bottom * pages.Unit);
            if (!header && !footer)
                continue;
            // The parts stand on the paper from left to right on a sheet from right to left too, unless their letters turn them round.
            var (left, right) = (pages.Print.Left * pages.Unit, across.Size - pages.Print.Right * pages.Unit);
            var third = (int)Math.Clamp((at.Flow.X(x) - at.Flow.X(across.Start, across.Size) - left) * 3 / Math.Max(1, right - left) + 1, 1, 3);
            var number = pages.Number(across, down);
            var (above, below, _) = pages.Print.Settings.HeaderFooter?.Of(number, (pages.Print.Settings.FirstPageNumber ?? 1) - 1 + number) ?? default;
            if (HeaderFooter.Mirrored(pages.Print, (header ? above : below) ?? ""))
                third = 4 - third;
            return new WindowHit(header ? WindowPart.PageHeader : WindowPart.PageFooter, cell, Level: third);
        }
        return default;
    }

    /// <summary>
    /// The line of the preview of the page breaks at a place, up to three pixels beside it; null for none. What dragging it to
    /// another row or column does is <see cref="Worksheet.MovePageLine"/>.
    /// </summary>
    public PageLine? PageLineAt(double x, double y)
    {
        var at = Current;
        return LineAt(at, at.Flow.FromRight ? Math.BitDecrement(at.Flow.X(x)) : x, y);
    }

    /// <summary>The line between pages, or around what prints, at a place as it is laid out.</summary>
    static PageLine? LineAt(WindowLayout at, double x, double y)
    {
        if (at.Breaks is not { } breaks || x < at.CellsLeft || y < at.CellsTop)
            return null;
        foreach (var line in breaks.Lines)
        foreach (var rows in at.Rows)
        foreach (var columns in at.Columns)
        {
            if (WindowPainter.PageLinePlace(line, rows, columns) is { } place && (line.Rows
                ? y >= place.Y - 2 && y < place.Bottom + 2 && x >= Math.Max(place.X, columns.Start) && x < Math.Min(place.Right, columns.End)
                : x >= place.X - 2 && x < place.Right + 2 && y >= Math.Max(place.Y, rows.Start) && y < Math.Min(place.Bottom, rows.End)))
                return line;
        }
        return null;
    }
}
