using FreeSlate.Drawing;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Auditing;

namespace FreeSlate.Xlsx.Painting;

// The arrows between formulas and what they read, and the circles around cells that break their rules. Places, widths and colors are those Excel gives the shapes these are
// as long as they show; how the sign of another sheet and the heads look is decided.
sealed partial class WindowPainter
{
    /// <summary>How many rows or columns out of sight are added up one by one; what lies beyond is taken to be as large as the sheet's lines are.</summary>
    const int Measured = 2_000;

    /// <summary>What lies on the cells of a pane.</summary>
    void Traces(Track rows, Track columns)
    {
        if (device.Sheet.Marks is not { } marks || rows.Lines.Length == 0 || columns.Lines.Length == 0)
            return;
        // The arrows from errors lie over the others (measured by the order of the shapes).
        foreach (var arrow in marks.Arrows.OrderBy(a => a.IsError))
            Trace(arrow, rows, columns);
        foreach (var range in marks.Circles)
            Circle(range, rows, columns);
    }

    /// <summary>The first and the last place at which rows stand: their own, but for those a named view sorts.</summary>
    static (int First, int Last) PlacesOf(Track rows, int first, int last) => rows.Order?.Span(first, last) ?? (first, last);

    /// <summary>Where a column or the row at a place begins, in or out of sight, in the pixels of the window.</summary>
    double Edge(Track track, int line, bool vertical)
    {
        int Size(int i) => vertical ? device.RowHeight(track.Order?.Row(i) ?? i) : device.ColumnWidth(i);
        var (first, last) = (track.Places[0], track.Places[^1]);
        if (line >= first && line <= last)
            return track.At[track.Index(line)];
        var (from, to) = line < first ? (line, first) : (last + 1, line);
        double sum = 0;
        for (var i = 0; i < Math.Min(to - from, Measured); i++)
            sum += Size(line < first ? to - 1 - i : from + i);
        if (to - from > Measured)
            sum *= (to - from) / (double)Measured;
        return line < first ? track.At[0] - sum : track.At[^1] + sum;
    }

    /// <summary>Where arrows of a cell begin and end: a quarter of its width from its left edge, in the middle of its height (measured with columns 14 to 214 points wide; a merged cell counts by its first).</summary>
    (double X, double Y) Knot(CellRef cell, Track rows, Track columns)
    {
        var (left, top) = (Edge(columns, cell.Column, false), Edge(rows, PlacesOf(rows, cell.Row, cell.Row).First, true));
        return (left + Math.Floor(device.ColumnWidth(cell.Column) / 4.0), top + device.RowHeight(cell.Row) / 2.0);
    }

    void Trace(SheetMarks.Arrow arrow, Track rows, Track columns)
    {
        if (arrow.Direction != TraceDirection.Cells)
        {
            Abroad(arrow, rows, columns);
            return;
        }
        var color = Rgb(arrow.IsError ? 0xFF0000u : 0x0000FFu);
        var single = arrow.From.IsSingleCell;
        if (!single)
        {
            var (upper, lower) = PlacesOf(rows, arrow.From.Row, arrow.From.LastRow);
            var (left, top) = (Edge(columns, arrow.From.Column, false), Edge(rows, upper, true));
            var (right, bottom) = (Edge(columns, arrow.From.LastColumn + 1, false), Edge(rows, lower + 1, true));
            Path($"M{At(left, top)}L{At(right, top)}L{At(right, bottom)}L{At(left, bottom)}Z", null, Rgb(0x0000FF), Thick);
        }
        var (from, to) = (Knot(arrow.From.First, rows, columns), Knot(arrow.To, rows, columns));
        Path($"M{At(from.X, from.Y)}L{At(to.X, to.Y)}", null, color, single ? Thin : Thick);
        Dot(from, color);
        Head(from, to, color);
    }

    /// <summary>The widths of the lines in points: of an arrow from one cell, and of one from a range, its frame and a circle.</summary>
    const double Thin = 0.75, Thick = 1.35;

    /// <summary>How many pixels of the window one of the sheet at 100 % is.</summary>
    double Zoom => device.Percent / 100;

    /// <summary>
    /// An arrow from or to other sheets, black and dashed: its far end lies where the column before the cell begins and the row above it, in the first two columns and the
    /// first three rows where the next ones end (measured).
    /// </summary>
    void Abroad(SheetMarks.Arrow arrow, Track rows, Track columns)
    {
        var cell = arrow.To;
        var knot = Knot(cell, rows, columns);
        var row = PlacesOf(rows, cell.Row, cell.Row).First;
        var far = (X: Edge(columns, cell.Column < 2 ? cell.Column + 2 : cell.Column - 1, false), Y: Edge(rows, row < 3 ? row + 2 : row - 1, true));
        var (from, to) = arrow.Direction == TraceDirection.FromOtherSheets ? (far, knot) : (knot, far);
        var black = Rgb(0x000000);
        var (length, dash, gap) = (Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y)), 6 * Zoom, 3 * Zoom);
        if (length <= 0)
            return;
        (double X, double Y) Along(double way) => (from.X + (to.X - from.X) * way / length, from.Y + (to.Y - from.Y) * way / length);
        var dashes = new List<string>();
        for (var way = 0.0; way < length && dashes.Count < 1_000; way += dash + gap)
        {
            var (a, b) = (Along(way), Along(Math.Min(length, way + dash)));
            dashes.Add($"M{At(a.X, a.Y)}L{At(b.X, b.Y)}");
        }
        Path(string.Concat(dashes), null, black, Thin);
        Dot(from, black);
        Head(from, to, black);
        // The sign: a small sheet with its lines.
        var (wide, high) = (Math.Round(14 * Zoom), Math.Round(11 * Zoom));
        var (left, top) = (Math.Round(far.X - wide / 2), Math.Round(far.Y - high / 2));
        string Box(double x0, double y0, double x1, double y1) => $"M{At(x0, y0)}L{At(x1, y0)}L{At(x1, y1)}L{At(x0, y1)}Z";
        Path(Box(left, top, left + wide, top + high), Rgb(0xFFFFFF), black, Thin);
        Path(Box(left, top, left + wide, top + Math.Round(high / 4)), black, null, 0);
        Path(string.Concat(new[] { 0.5, 0.75 }.Select(share => $"M{At(left, top + high * share)}L{At(left + wide, top + high * share)}")
            .Concat(new[] { 1 / 3.0, 2 / 3.0 }.Select(share => $"M{At(left + wide * share, top + high / 4)}L{At(left + wide * share, top + high)}"))), null, black, Thin / 2);
    }

    void Path(string data, RgbColor? fill, RgbColor? stroke, double width) => items.Add(new PathsItem([new PathItem(data, fill, stroke, width * Zoom * 96 * pt / 72)]));

    /// <summary>The round point an arrow begins with.</summary>
    void Dot((double X, double Y) place, RgbColor color)
    {
        var radius = 2 * Zoom;
        Path(Oval(place.X - radius, place.Y - radius, place.X + radius, place.Y + radius), color, null, 0);
    }

    /// <summary>The tip an arrow ends with, twice as long as it is wide.</summary>
    void Head((double X, double Y) from, (double X, double Y) to, RgbColor color)
    {
        var (dx, dy) = (to.X - from.X, to.Y - from.Y);
        var length = Math.Sqrt(dx * dx + dy * dy);
        if (length <= 0)
            return;
        (dx, dy) = (dx / length, dy / length);
        var (back, side) = (8 * Zoom, 2.5 * Zoom);
        var (x, y) = (to.X - dx * back, to.Y - dy * back);
        Path($"M{At(to.X, to.Y)}L{At(x - dy * side, y + dx * side)}L{At(x + dy * side, y - dx * side)}Z", color, null, 0);
    }

    string Oval(double left, double top, double right, double bottom)
    {
        // Four curves; what is a quarter of an ellipse differs from one of them by less than a thousandth.
        const double bend = 0.5523;
        var (x, y, a, b) = ((left + right) / 2, (top + bottom) / 2, (right - left) / 2, (bottom - top) / 2);
        return $"M{At(x + a, y)}C{At(x + a, y + b * bend)} {At(x + a * bend, y + b)} {At(x, y + b)}C{At(x - a * bend, y + b)} {At(x - a, y + b * bend)} {At(x - a, y)}"
            + $"C{At(x - a, y - b * bend)} {At(x - a * bend, y - b)} {At(x, y - b)}C{At(x + a * bend, y - b)} {At(x + a, y - b * bend)} {At(x + a, y)}Z";
    }

    /// <summary>
    /// A red ellipse five pixels wider than the cell on both sides and two higher, cut at the sheet's edges; that of merged cells is as wide as they are and as high as their
    /// first row (all measured).
    /// </summary>
    void Circle(RangeRef cells, Track rows, Track columns)
    {
        var row = PlacesOf(rows, cells.Row, cells.Row).First;
        var (left, top) = (Edge(columns, cells.Column, false), Edge(rows, row, true));
        var (right, bottom) = (Edge(columns, cells.LastColumn + 1, false), Edge(rows, row + 1, true));
        if (right <= left || bottom <= top || right < columns.Start - 8 || left > columns.End + 8 || bottom < rows.Start - 8 || top > rows.End + 8)
            return;
        var (wide, high) = (5 * Zoom, 2 * Zoom);
        Path(Oval(cells.Column == 0 ? left : left - wide, row == 0 ? top : top - high, right + wide, bottom + high), null, Rgb(0xFF0000), Thick);
    }
}
