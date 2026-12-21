using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The sheet's drawings on a page: pictures, shapes, text boxes and charts over the cells, each where its anchor puts
/// it. Measured with tests/corpus/xlsx/print/d-objects and d-extent:
/// <list type="bullet">
/// <item>The drawings lie 4 pixels left of and above the cells: their columns and rows begin at the margins, where the
/// cells begin 4 pixels further in.</item>
/// <item>An offset into a cell is as much of the printed cell as of the cell on the screen; an object anchored by one
/// cell keeps its own size on paper, scaled with the sheet.</item>
/// <item>The page cuts them 4 pixels beyond its last column and row, at the margins before its first.</item>
/// <item>Objects in print titles print on every page with them (d-layout's L4); a hidden column or row takes no room
/// under an object (L5).</item>
/// </list>
/// </summary>
sealed partial class PagePainter
{
    /// <summary>What keeps the pictures of the page's drawings (see SheetDrawings.Pictures), or null.</summary>
    object? keeps;

    void Drawings()
    {
        if (rows.Length == 0 || columns.Length == 0 || print.Drawings is not { } drawings)
            return;
        var (pageLeft, pageTop, pageRight, pageBottom) = (xs[0] - 4, ys[0] - 4, xs[^1] + 4, ys[^1] + 4);
        foreach (var anchor in drawings.Anchors)
        {
            var left = LineAt(anchor.Column, false, columns, xs, print.ColumnWidth) - 4 + SheetDrawings.Offset(anchor.ColumnOffset, print.ColumnWidth(anchor.Column), print.ScreenWidth(anchor.Column));
            var top = LineAt(anchor.Row, false, rows, ys, print.RowHeight) - 4 + SheetDrawings.Offset(anchor.RowOffset, print.RowHeight(anchor.Row), print.ScreenHeight(anchor.Row));
            double right, bottom;
            if (anchor.Sized)
            {
                right = left + SheetDrawings.Size(anchor.Width, print.Scale);
                bottom = top + SheetDrawings.Size(anchor.Height, print.Scale);
            }
            else
            {
                right = LineAt(anchor.ToColumn, anchor.ToColumnOffset == 0, columns, xs, print.ColumnWidth)
                        - 4 + SheetDrawings.Offset(anchor.ToColumnOffset, print.ColumnWidth(anchor.ToColumn), print.ScreenWidth(anchor.ToColumn));
                bottom = LineAt(anchor.ToRow, anchor.ToRowOffset == 0, rows, ys, print.RowHeight)
                         - 4 + SheetDrawings.Offset(anchor.ToRowOffset, print.RowHeight(anchor.ToRow), print.ScreenHeight(anchor.ToRow));
            }
            if (double.IsNaN(left + top + right + bottom) || right < pageLeft || left > pageRight || bottom < pageTop || top > pageBottom)
                continue;
            var drawn = drawings.Render(anchor, job.Paint, left * Pt, top * Pt, Math.Max(0, right - left) * Pt, Math.Max(0, bottom - top) * Pt);
            if (drawn.Count == 0)
                continue;
            keeps ??= drawings.Pictures;
            items.Add(new ClipItem(pageLeft * Pt, pageTop * Pt, (pageRight - pageLeft) * Pt, (pageBottom - pageTop) * Pt, drawn));
        }
    }

    /// <summary>
    /// A chart sheet's chart: at the size its drawing gives it, its corner where the left and top margins meet, as Excel
    /// prints it whatever room the margins leave, and cut at the margins (tests/corpus/xlsx/print/d-charts' C1 and C2).
    /// </summary>
    void ChartSheet()
    {
        if (print.Drawings is not { } drawings)
            return;
        const double EmuPerPixel = 914400.0 / 600;
        var (width, height) = (Math.Max(0, print.PageWidth - print.Left - print.Right), Math.Max(0, print.PageHeight - print.Top - print.Bottom));
        foreach (var anchor in drawings.Anchors)
        {
            var (x, y) = (print.Left + anchor.ColumnOffset / EmuPerPixel, print.Top + anchor.RowOffset / EmuPerPixel);
            var drawn = drawings.Render(anchor, job.Paint, x * Pt, y * Pt, anchor.Width / EmuPerPixel * Pt, anchor.Height / EmuPerPixel * Pt);
            if (drawn.Count == 0)
                continue;
            keeps ??= drawings.Pictures;
            items.Add(new ClipItem(print.Left * Pt, print.Top * Pt, width * Pt, height * Pt, drawn));
        }
    }

    /// <summary>
    /// Where a sheet column or row begins on the page (lines are the page's, at their places), also for those before and
    /// after the page's and for hidden ones among them; NaN for one between print titles and the page's own, unless an
    /// object ends where it begins (ending) and that is where the titles end.
    /// </summary>
    static double LineAt(int line, bool ending, int[] lines, double[] at, Func<int, int> size)
    {
        var i = Array.BinarySearch(lines, line);
        if (i >= 0)
            return at[i];
        i = ~i;
        if (i == 0)
        {
            var edge = at[0];
            for (var k = line; k < lines[0]; k++)
                edge -= size(k);
            return edge;
        }
        if (i == lines.Length)
        {
            var edge = at[^1];
            for (var k = lines[^1] + 1; k < line; k++)
                edge += size(k);
            return edge;
        }
        var hidden = true;
        for (var k = line; k < lines[i] && hidden; k++)
            hidden = size(k) == 0;
        if (hidden)
            return at[i];
        for (var k = lines[i - 1] + 1; k < line && ending; k++)
            ending = size(k) == 0;
        return ending ? at[i] : double.NaN;
    }
}
