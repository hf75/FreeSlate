using System.Globalization;
using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Auditing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Printing;

// The arrows between formulas and what they read, and the circles around cells that break their rules, over the objects of a page.
sealed partial class PagePainter
{
    /// <summary>
    /// Excel prints the arrows in the sizes they have in its window, each on every page whose cells it touches and there up to the paper's edge, but no circles (measured with
    /// all kinds of arrows at 100 and 60 percent). In files of other programs they print as LibreOffice prints them, with the circles and cut at the page's cells; arrows to
    /// other sheets it does not show (measured with version 26.8; the frames around the cells of an arrow, which it puts twice as far from the sheet's corner as they are,
    /// stand around these here).
    /// </summary>
    void Traces()
    {
        if (sheet.Marks is not { } marks || rows.Length == 0 || columns.Length == 0)
            return;
        var paths = new List<PathItem>();
        // The arrows from errors lie over the others (measured by the order of the shapes).
        foreach (var arrow in print.AsSaid ? marks.Arrows : [.. marks.Arrows.OrderBy(a => a.IsError)])
            Trace(arrow, paths);
        foreach (var range in print.AsSaid ? marks.Circles : [])
        {
            var box = Around(range);
            var (wide, high) = (Hundredths(SheetPrint.CircleWide), Hundredths(SheetPrint.CircleHigh));
            if (Touches(box.Left - wide, box.Top - high, box.Right + wide, box.Bottom + high))
                paths.Add(new PathItem(Path.Oval(box.Left - wide, box.Top - high, box.Right + wide, box.Bottom + high), null, Red, 0.55 / 25.4 * 72 * Share));
        }
        if (paths.Count > 0)
            items.Add(print.AsSaid ? new ClipItem(xs[0] * Pt, ys[0] * Pt, (xs[^1] - xs[0]) * Pt, (ys[^1] - ys[0]) * Pt, [new PathsItem(paths)]) : new PathsItem(paths));
    }

    static readonly RgbColor Red = new(1, 0, 0), Blue = new(0, 0, 1), Black = new(0, 0, 0);

    MarkPath Path => new((x, y) => string.Create(CultureInfo.InvariantCulture, $"{(flow.X(x) + DrawingsAside) * Pt:0.###} {y * Pt:0.###}"));

    double Share => device.Percent / 100;

    double Points(double points) => points * Share / Pt;

    double Hundredths(double hundredths) => Points(hundredths / 2540 * 72);

    /// <summary>The lines around cells, on the page or beside it.</summary>
    (double Left, double Top, double Right, double Bottom) Around(RangeRef range) =>
        (LineAt(range.Column, false, columns, xs, device.ColumnWidth) + DrawingShift, LineAt(range.Row, false, rows, ys, device.RowHeight) + DrawingShift,
            LineAt(range.LastColumn + 1, false, columns, xs, device.ColumnWidth) + DrawingShift, LineAt(range.LastRow + 1, false, rows, ys, device.RowHeight) + DrawingShift);

    /// <summary>Whether something lies on the page's cells; nothing does whose place among print titles cannot be told.</summary>
    bool Touches(double left, double top, double right, double bottom) => right >= xs[0] && left <= xs[^1] && bottom >= ys[0] && top <= ys[^1];

    bool Touches((double X, double Y) one, (double X, double Y) other, double more) =>
        Touches(Math.Min(one.X, other.X) - more, Math.Min(one.Y, other.Y) - more, Math.Max(one.X, other.X) + more, Math.Max(one.Y, other.Y) + more);

    /// <summary>Where arrows of a cell begin and end: a quarter of its width from its left edge, in the middle of its height.</summary>
    (double X, double Y) Knot(CellRef cell)
    {
        var box = Around(new RangeRef(cell));
        var (across, down) = ((box.Right - box.Left) / 4, (box.Bottom - box.Top) / 2);
        return print.AsSaid ? (box.Left + across, box.Top + down) : (box.Left + Math.Floor(across), box.Top + Math.Round(down, MidpointRounding.AwayFromZero));
    }

    void Trace(SheetMarks.Arrow arrow, List<PathItem> paths)
    {
        if (arrow.Direction != TraceDirection.Cells)
        {
            Abroad(arrow, paths);
            return;
        }
        var (from, to, single, color) = (Knot(arrow.From.First), Knot(arrow.To), arrow.From.IsSingleCell, arrow.IsError ? Red : Blue);
        if (!single && Around(arrow.From) is var box && Touches(box.Left, box.Top, box.Right, box.Bottom))
            paths.Add(new PathItem(Path.Box(box.Left, box.Top, box.Right, box.Bottom), null, Blue, print.AsSaid ? Thinnest : 1.35 * Share));
        if (!Touches(from, to, Points(2.5)))
            return;
        if (print.AsSaid)
            Drawn(from, Hundredths(87), to, single, color, paths);
        else
        {
            paths.Add(new PathItem(Path.Line(from, MarkPath.Along(to, from, Points(5))), null, color, (single ? 0.75 : 1.35) * Share));
            Ends(from, to, color, paths);
        }
        if (print.AsSaid)
            paths.Add(new PathItem(Path.Dot(from, Hundredths(100)), color, null, 0));
    }

    /// <summary>The thinnest line LibreOffice draws.</summary>
    const double Thinnest = 0.1;

    /// <summary>An arrow of LibreOffice from some way behind a place, with its head.</summary>
    void Drawn((double X, double Y) from, double behind, (double X, double Y) to, bool single, RgbColor color, List<PathItem> paths)
    {
        paths.Add(new PathItem(Path.Line(MarkPath.Along(from, to, behind), MarkPath.Along(to, from, Hundredths(287))), null, color, single ? Thinnest : 0.5 / 25.4 * 72 * Share));
        paths.Add(new PathItem(Path.Head(from, to, Hundredths(300), Hundredths(100)), color, null, 0));
    }

    /// <summary>The point and the head of an arrow of Excel.</summary>
    void Ends((double X, double Y) from, (double X, double Y) to, RgbColor color, List<PathItem> paths)
    {
        paths.Add(new PathItem(Path.Dot(from, Points(2)), color, null, 0));
        paths.Add(new PathItem(Path.Head(from, to, Points(6), Points(2)), color, null, 0));
    }

    /// <summary>
    /// An arrow from or to other sheets. Excel's is black and dashed; its far end lies where the column before the cell begins and the row above it, in the first two columns and
    /// the first three rows where the next ones end, and the sign of the sheet stands above that, on the side away from the cell. LibreOffice's sign is a square on its corner a
    /// centimeter left of and above the place in the cell, right of or below it where there is no room.
    /// </summary>
    void Abroad(SheetMarks.Arrow arrow, List<PathItem> paths)
    {
        var (cell, knot) = (arrow.To, Knot(arrow.To));
        if (print.AsSaid)
        {
            if (arrow.Direction == TraceDirection.ToOtherSheets)
                return;
            var (corner, away) = (Around(new RangeRef(0, 0, 0, 0)), Hundredths(1000));
            var sign = (X: knot.X - corner.Left < away ? knot.X + away : knot.X - away, Y: knot.Y - corner.Top < away ? knot.Y + away : knot.Y - away);
            if (!Touches(sign, knot, Hundredths(212)))
                return;
            var color = arrow.IsError ? Red : Blue;
            Drawn(sign, Hundredths(130), knot, true, color, paths);
            paths.Add(new PathItem(Path.Lozenge(sign, Hundredths(212)), color, null, 0));
            return;
        }
        var far = (X: LineAt(cell.Column < 2 ? cell.Column + 2 : cell.Column - 1, false, columns, xs, device.ColumnWidth) + DrawingShift,
            Y: LineAt(cell.Row < 3 ? cell.Row + 2 : cell.Row - 1, false, rows, ys, device.RowHeight) + DrawingShift);
        var size = Points(15.36);
        if (!Touches(far, knot, size))
            return;
        var (from, to) = arrow.Direction == TraceDirection.FromOtherSheets ? (far, knot) : (knot, far);
        paths.Add(new PathItem(Path.Dashes(from, MarkPath.Along(to, from, Points(5)), Points(6), Points(2.25)), null, Black, 0.75 * Share));
        Ends(from, to, Black, paths);
        var (left, top) = (far.X < knot.X ? far.X - size : far.X, far.Y - size);
        paths.Add(new PathItem(Path.Box(left, top, left + size, top + size), new RgbColor(1, 1, 1), Black, 0.75 * Share));
        paths.Add(new PathItem(Path.Box(left, top, left + size, top + size / 4), Black, null, 0));
        paths.Add(new PathItem(Path.Rules(left, top, size, size), null, Black, 0.375 * Share));
    }
}
